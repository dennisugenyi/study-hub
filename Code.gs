/**
 * Medical Study Hub — backend (Google Apps Script)
 * Handles: PIN sign-in, progress sync between devices, a read-only parent view,
 * and the AI tools (mnemonic maker, short-answer marking, viva, fresh questions) through Anthropic's API.
 * All times use Lagos time.
 */

var TAB_SETTINGS = 'Settings', TAB_PROGRESS = 'Progress', TAB_LOG = 'AI log';
var CHUNK = 45000; // characters per cell for saved progress
var SHEET_ID = '1eqOzCdOT5c815ooqFyTGaLUfFIv2ycc0YyTOB5aGqUo';
var TZ = 'Africa/Lagos';
function book() { return SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID); }

var SETTINGS_ROWS = [
  ['Setting', 'Value', 'Notes'],
  ['Anthropic API key', '', 'Paste your Anthropic API key here once. The first time the app uses it, it is moved into hidden storage and this cell is cleared.'],
  ['Model', 'claude-sonnet-5-5', 'The AI model used for mnemonics and marking.'],
  ['Monthly AI spending limit (USD)', 5, 'AI requests stop for the rest of the month once this amount is reached.'],
  ['Daily AI request limit', 60, 'Maximum AI requests per day.'],
  ['Price per million input tokens (USD)', 2, 'Used to estimate spend in the AI log.'],
  ['Price per million output tokens (USD)', 10, 'Used to estimate spend in the AI log.']
];

/* ---------- Sheet set-up and menu ---------- */

function say(msg) { try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); } }

/** Run from the editor to wipe the PIN, sign out all devices and clear saved progress (fresh start). */
function clearAllData() {
  ['PIN_HASH', 'PIN_SALT', 'TOKENS', 'FAILS', 'LOCK_UNTIL'].forEach(function (k) { props().deleteProperty(k); });
  var sh = book().getSheetByName(TAB_PROGRESS);
  if (sh && sh.getLastRow() >= 2) sh.deleteRow(2);
  say('PIN, sign-ins and saved progress cleared.');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Study Hub')
    .addItem('Set up sheet', 'setupSheet')
    .addItem('Reset PIN (a new one will be created in the app)', 'resetPin')
    .addItem('Sign out all devices', 'signOutAll')
    .addItem('Show this month\'s AI spend', 'showSpend')
    .addToUi();
}

function setupSheet() {
  var ss = book();
  ss.setSpreadsheetTimeZone(TZ);
  var s = ss.getSheetByName(TAB_SETTINGS) || ss.insertSheet(TAB_SETTINGS);
  if (s.getLastRow() < 2) {
    s.getRange(1, 1, SETTINGS_ROWS.length, 3).setValues(SETTINGS_ROWS);
    s.getRange(1, 1, 1, 3).setFontWeight('bold');
    s.setColumnWidth(1, 260); s.setColumnWidth(2, 220); s.setColumnWidth(3, 520);
    s.setFrozenRows(1);
  }
  var p = ss.getSheetByName(TAB_PROGRESS) || ss.insertSheet(TAB_PROGRESS);
  if (p.getLastRow() < 1) {
    p.getRange(1, 1, 1, 3).setValues([['Last saved (Lagos time)', 'Version', 'Saved progress — do not edit']]).setFontWeight('bold');
    p.setFrozenRows(1);
  }
  var l = ss.getSheetByName(TAB_LOG) || ss.insertSheet(TAB_LOG);
  if (l.getLastRow() < 1) {
    l.getRange(1, 1, 1, 6).setValues([['Time (Lagos)', 'Tool', 'Subject', 'Input tokens', 'Output tokens', 'Estimated cost (USD)']]).setFontWeight('bold');
    l.setFrozenRows(1);
  }
  var first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0) ss.deleteSheet(first);
}

function resetPin() {
  var pr = PropertiesService.getScriptProperties();
  ['PIN_HASH', 'PIN_SALT', 'TOKENS', 'FAILS', 'LOCK_UNTIL'].forEach(function (k) { pr.deleteProperty(k); });
  say('PIN cleared. The next time the app is opened online, it will ask for a new PIN.');
}

function signOutAll() {
  PropertiesService.getScriptProperties().deleteProperty('TOKENS');
  PropertiesService.getScriptProperties().deleteProperty('PTOKENS');
  say('All devices have been signed out (including the parent view).');
}

function showSpend() {
  var u = usageNow();
  say('This month: ' + u.monthCount + ' AI requests, about $' + u.monthCost.toFixed(2) +
    ' (limit $' + num(setting('Monthly AI spending limit (USD)'), 5) + '). Today: ' + u.dayCount + ' requests.');
}

/* ---------- Web app entry points ---------- */

function doGet() { return out({ ok: true, app: 'Medical Study Hub backend' }); }

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var a = String(req.action || '');
    if (a === 'status') return out({ ok: true, pinSet: !!props().getProperty('PIN_HASH') });
    if (a === 'setpin') return out(setPin(req.pin));
    if (a === 'login') return out(login(req.pin));
    if (a === 'pstatus') return out({ ok: true, set: !!parentHash() });
    if (a === 'plogin') return out(parentLogin(req.pin));
    if (a === 'peek') { checkPToken(req.ptoken); return out(loadProgress()); }
    if (a === 'plogout') { dropPToken(req.ptoken); return out({ ok: true }); }
    checkToken(req.token);
    if (a === 'logout') { dropToken(req.token); return out({ ok: true }); }
    if (a === 'load') return out(loadProgress());
    if (a === 'save') return out(saveProgress(req.s, req.t));
    if (a === 'ai') return out(aiRequest(req));
    return out({ ok: false, code: 'bad_action', message: 'Unknown request.' });
  } catch (err) {
    return out({ ok: false, code: err.code || 'error', message: err.message || String(err) });
  }
}

/* ---------- PIN and tokens ---------- */

function props() { return PropertiesService.getScriptProperties(); }
function fail(code, message) { var e = new Error(message); e.code = code; throw e; }
function hash(salt, pin) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin, Utilities.Charset.UTF_8));
}
function validPin(pin) { return /^\d{4,6}$/.test(String(pin || '')); }

function setPin(pin) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (props().getProperty('PIN_HASH')) fail('pin_exists', 'A PIN already exists. Sign in with it.');
    if (!validPin(pin)) fail('bad_pin', 'The PIN must be 4 to 6 digits.');
    var salt = Utilities.getUuid();
    props().setProperties({ PIN_SALT: salt, PIN_HASH: hash(salt, pin) });
    return { ok: true, token: newToken() };
  } finally { lock.releaseLock(); }
}

function login(pin) {
  var pr = props();
  var until = Number(pr.getProperty('LOCK_UNTIL') || 0);
  if (until > Date.now()) fail('locked', 'Too many wrong PINs. Try again in ' + Math.ceil((until - Date.now()) / 60000) + ' minutes.');
  if (!pr.getProperty('PIN_HASH')) fail('no_pin', 'No PIN has been created yet.');
  if (validPin(pin) && hash(pr.getProperty('PIN_SALT'), pin) === pr.getProperty('PIN_HASH')) {
    pr.setProperty('FAILS', '0');
    return { ok: true, token: newToken() };
  }
  var fails = Number(pr.getProperty('FAILS') || 0) + 1;
  pr.setProperty('FAILS', String(fails));
  if (fails >= 5) { pr.setProperty('LOCK_UNTIL', String(Date.now() + 15 * 60000)); pr.setProperty('FAILS', '0'); fail('locked', 'Too many wrong PINs. Try again in 15 minutes.'); }
  fail('wrong_pin', 'Wrong PIN. ' + (5 - fails) + ' tries left.');
}

function tokens() { try { return JSON.parse(props().getProperty('TOKENS') || '[]'); } catch (e) { return []; } }
function newToken() {
  var t = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  var list = tokens(); list.push(t); while (list.length > 6) list.shift();
  props().setProperty('TOKENS', JSON.stringify(list));
  return t;
}
function checkToken(t) { if (!t || tokens().indexOf(t) < 0) fail('auth', 'Please sign in again with your PIN.'); }
function dropToken(t) { props().setProperty('TOKENS', JSON.stringify(tokens().filter(function (x) { return x !== t; }))); }

/* ---------- Parent view (read-only) ---------- */
// The parent PIN is typed into the 'Parent PIN' row of the Settings tab. On first use it is
// stored as a salted hash in hidden storage and the cell is cleared. Parent sign-ins can only
// read progress (action 'peek'); they cannot save, sign in as the student or use the AI tools.

var PARENT_ROW = 'Parent PIN';
var PARENT_SAVED = 'Saved securely (hidden). Type a new 4 to 6 digit PIN here to change it.';

function ensureParentRow() {
  var sh = book().getSheetByName(TAB_SETTINGS);
  if (!sh) return;
  var v = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === PARENT_ROW) return;
  sh.appendRow([PARENT_ROW, '', 'Type a 4 to 6 digit PIN here for the read-only parent view in the app. After it is first used it is hidden and this cell is cleared.']);
  sh.getRange(sh.getLastRow(), 2).setNumberFormat('@');
}

function parentHash() {
  ensureParentRow();
  var pr = props(), cell = String(setting(PARENT_ROW) || '').trim();
  if (validPin(cell)) {
    var salt = Utilities.getUuid();
    pr.setProperties({ PARENT_SALT: salt, PARENT_HASH: hash(salt, cell) });
    pr.deleteProperty('PTOKENS'); pr.setProperty('PFAILS', '0');
    setSetting(PARENT_ROW, PARENT_SAVED);
  }
  return pr.getProperty('PARENT_HASH') || '';
}

function parentLogin(pin) {
  var pr = props();
  var until = Number(pr.getProperty('PLOCK_UNTIL') || 0);
  if (until > Date.now()) fail('locked', 'Too many wrong PINs. Try again in ' + Math.ceil((until - Date.now()) / 60000) + ' minutes.');
  var h = parentHash();
  if (!h) fail('no_pin', 'No parent PIN has been set yet. Type one into the Parent PIN row of the Settings tab in the Google Sheet.');
  if (validPin(pin) && hash(pr.getProperty('PARENT_SALT'), pin) === h) {
    pr.setProperty('PFAILS', '0');
    var t = 'p' + Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
    var list = ptokens(); list.push(t); while (list.length > 4) list.shift();
    pr.setProperty('PTOKENS', JSON.stringify(list));
    return { ok: true, ptoken: t };
  }
  var fails = Number(pr.getProperty('PFAILS') || 0) + 1;
  pr.setProperty('PFAILS', String(fails));
  if (fails >= 5) { pr.setProperty('PLOCK_UNTIL', String(Date.now() + 15 * 60000)); pr.setProperty('PFAILS', '0'); fail('locked', 'Too many wrong PINs. Try again in 15 minutes.'); }
  fail('wrong_pin', 'Wrong PIN. ' + (5 - fails) + ' tries left.');
}

function ptokens() { try { return JSON.parse(props().getProperty('PTOKENS') || '[]'); } catch (e) { return []; } }
function checkPToken(t) { if (!t || ptokens().indexOf(t) < 0) fail('pauth', 'Please enter the parent PIN again.'); }
function dropPToken(t) { props().setProperty('PTOKENS', JSON.stringify(ptokens().filter(function (x) { return x !== t; }))); }

/* ---------- Progress sync ---------- */

function progressSheet() {
  var sh = book().getSheetByName(TAB_PROGRESS);
  if (!sh) { setupSheet(); sh = book().getSheetByName(TAB_PROGRESS); }
  return sh;
}

function loadProgress() {
  var sh = progressSheet();
  if (sh.getLastRow() < 2) return { ok: true, t: 0, s: '' };
  var row = sh.getRange(2, 1, 1, Math.max(3, sh.getLastColumn())).getValues()[0];
  return { ok: true, t: Number(row[1]) || 0, s: row.slice(2).join('') };
}

function saveProgress(s, t) {
  s = String(s || ''); t = Number(t) || 0;
  if (!s) fail('bad_data', 'Nothing to save.');
  try { JSON.parse(s); } catch (e) { fail('bad_data', 'Progress data was damaged and not saved.'); }
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = progressSheet();
    var cur = sh.getLastRow() >= 2 ? Number(sh.getRange(2, 2).getValue()) || 0 : 0;
    if (t < cur) return { ok: true, stale: true, t: cur };
    var parts = [];
    for (var i = 0; i < s.length; i += CHUNK) parts.push(s.substring(i, i + CHUNK));
    var width = Math.max(sh.getLastColumn(), 2 + parts.length);
    var row = [new Date(), t].concat(parts);
    while (row.length < width) row.push('');
    sh.getRange(2, 1, 1, width).setValues([row]);
    sh.getRange(2, 1).setNumberFormat('dd mmm yyyy, hh:mm');
    return { ok: true, t: t };
  } finally { lock.releaseLock(); }
}

/* ---------- Settings and usage ---------- */

function setting(name) {
  var sh = book().getSheetByName(TAB_SETTINGS);
  if (!sh) return '';
  var v = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === name) return v[i][1];
  return '';
}
function setSetting(name, value) {
  var sh = book().getSheetByName(TAB_SETTINGS);
  var v = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === name) { sh.getRange(i + 1, 2).setValue(value); return; }
}
function num(v, d) { var n = Number(v); return isFinite(n) && v !== '' ? n : d; }

function apiKey() {
  var k = props().getProperty('ANTHROPIC_KEY');
  var cell = String(setting('Anthropic API key') || '').trim();
  if (cell && cell.indexOf('sk-') === 0) {
    props().setProperty('ANTHROPIC_KEY', cell);
    setSetting('Anthropic API key', 'Saved securely (hidden) — paste a new key here to replace it');
    k = cell;
  }
  if (!k) fail('no_key', 'The AI tools are not switched on yet (no API key in the Settings tab).');
  return k;
}

function usageNow() {
  var tz = TZ, now = new Date();
  var m = Utilities.formatDate(now, tz, 'yyyy-MM'), d = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var sh = book().getSheetByName(TAB_LOG);
  var r = { monthCost: 0, monthCount: 0, dayCount: 0 };
  if (!sh || sh.getLastRow() < 2) return r;
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  v.forEach(function (row) {
    if (!(row[0] instanceof Date)) return;
    if (Utilities.formatDate(row[0], tz, 'yyyy-MM') === m) { r.monthCost += Number(row[5]) || 0; r.monthCount++; }
    if (Utilities.formatDate(row[0], tz, 'yyyy-MM-dd') === d) r.dayCount++;
  });
  return r;
}

/* ---------- AI tools ---------- */

var SYSTEM = 'You are a study assistant inside a revision app used by a second-year (200-level) preclinical medical student in Nigeria. ' +
  'You only help with medical-school study content: anatomy, physiology, embryology, histology and biochemistry. ' +
  'If a request is not about these subjects, or is inappropriate, reply only with: "I can only help with your medical study topics." ' +
  'Be accurate, clear, kind and respectful, and keep everything suitable for a young student.';

var STYLES = {
  c: 'Use a standard, widely taught mnemonic if one exists.',
  n: 'Make it relatable to everyday life in Nigeria: Nigerian names, foods (jollof, dodo, suya, eba), places (Lagos, Ibadan, Abuja), transport (danfo, okada, keke), Pidgin phrases, Nollywood and Afrobeats culture. Keep it respectful.',
  a: 'Build it around popular anime and cartoons (for example Naruto, One Piece, Dragon Ball, Attack on Titan, Tom and Jerry, Spider-Man). Use character names and situations only; do not quote song lyrics.'
};

function clip(s, n) { s = String(s == null ? '' : s); return s.length > n ? s.substring(0, n) : s; }

function aiRequest(req) {
  var limitMonth = num(setting('Monthly AI spending limit (USD)'), 5);
  var limitDay = num(setting('Daily AI request limit'), 60);
  var u = usageNow();
  if (u.monthCost >= limitMonth) fail('limit', 'This month\'s AI limit has been reached. The AI tools will work again next month.');
  if (u.dayCount >= limitDay) fail('limit', 'Today\'s AI limit has been reached. Try again tomorrow.');

  var subject = clip(req.subject, 40), kind = String(req.kind || ''), prompt, maxTok;
  if (kind === 'mnemonic') {
    var topic = clip(req.topic, 200).trim();
    if (!topic) fail('bad_input', 'Type a topic first.');
    prompt = 'Subject: ' + subject + '. Unit: ' + clip(req.unit, 80) + '.\n' +
      'Make ONE short, memorable and accurate mnemonic for: "' + topic + '".\n' +
      'Style: ' + (STYLES[req.style] || STYLES.c) + '\n' +
      'The science must be correct and in the standard order. Reply in plain text, no markdown, in this form:\n' +
      'Mnemonic: <the phrase>\nStands for: <each letter or word and what it means, in order>\nTip: <one short sentence on how to use or remember it>';
    maxTok = 1500;
  } else if (kind === 'mark') {
    var pts = (req.points || []).slice(0, 8).map(function (p) { return clip(p, 300); });
    var ans = clip(req.answer, 4000).trim();
    if (!pts.length || !ans) fail('bad_input', 'Nothing to mark.');
    prompt = 'Act as a fair ' + subject.toLowerCase() + ' examiner marking the student\'s short answer.\n' +
      'Question: ' + clip(req.question, 600) + '\nMarking points:\n' +
      pts.map(function (p, i) { return (i + 1) + '. ' + p; }).join('\n') +
      '\nStudent answer:\n"""\n' + ans + '\n"""\n' +
      'Decide for each marking point whether the answer clearly covers it (accept correct wording that differs, and correct alternative examples). ' +
      'Do not give credit for wrong facts. Then write feedback of 2 to 4 short sentences addressed to the student: what was good, what was missing or wrong, and one tip. ' +
      'Reply with JSON only: {"covered":[true or false for each point, in order],"feedback":"..."}';
    maxTok = 1500;
  } else if (kind === 'viva') {
    var hist = (req.history || []).slice(0, 10).map(function (h) { return { q: clip(h && h.q, 600), a: clip(h && h.a, 1500) }; });
    var total = Math.max(1, Math.min(10, parseInt(req.total, 10) || 5));
    var ctx = clip(req.context, 4000), unit = clip(req.unit, 80);
    var last = hist.length >= total;
    prompt = 'You are a friendly but rigorous oral (viva) examiner in ' + subject + ' for a 200-level (second-year preclinical) MBBS student in Nigeria. Unit: ' + unit + '.\n' +
      'Keep to the scope and depth of these course notes:\n<<<\n' + ctx + '\n>>>\n' +
      (!hist.length ? 'Ask the first viva question: one clear, direct question an examiner would ask on this unit. Reply with JSON only: {"next":"<question>"}' :
      'The viva so far:\n' + hist.map(function (x, i) { return 'Q' + (i + 1) + ': ' + x.q + '\nStudent: ' + x.a; }).join('\n') + '\n\n' +
      'Judge ONLY the student\'s last answer. verdict is "good" (correct and reasonably complete), "partial" or "wrong". feedback is 2 to 3 short sentences to the student: what was right, what was missing or wrong, and the key correct points. ' +
      (last ? 'This was the final question, so next must be an empty string. ' : 'Then ask the next question in "next": if the answer was partial or wrong, ask a simpler follow-up on the same point; if good, go one step deeper or move to another important topic of the unit. Never repeat an earlier question. ') +
      'Reply with JSON only: {"verdict":"good|partial|wrong","feedback":"...","next":"..."}');
    maxTok = 1200;
  } else if (kind === 'quiz') {
    var qctx = clip(req.context, 4000), qunit = clip(req.unit, 80), focus = clip(req.focus, 300);
    var avoid = (req.avoid || []).slice(0, 30).map(function (x) { return '- ' + clip(x, 160); }).join('\n');
    prompt = 'You write exam practice questions for a 200-level (second-year preclinical) MBBS student in Nigeria. Subject: ' + subject + '. Unit: ' + qunit + '.\n' +
      'Base every question on these course notes and keep to their depth:\n<<<\n' + qctx + '\n>>>\n' +
      'Focus mostly on these topics this time: ' + focus + '.\nDo not repeat or closely reword any of these existing questions:\n' + avoid + '\n\n' +
      'Write exactly 10 new questions: 7 multiple choice (4 options, exactly one correct, plausible distractors), 2 fill-in-the-gap (use ___ for each blank, 1 or 2 blanks) and 1 short answer with 3 to 5 marking points. Every fact must be correct. Give a one or two sentence explanation for each.\n' +
      'Reply with a JSON array only, no other text, using exactly these shapes:\n{"t":"mcq","q":"...","o":["A","B","C","D"],"a":<index of the correct option 0-3>,"e":"..."}\n{"t":"gap","q":"text with ___","a":[["answer","accepted alternative"]],"e":"..."} (one inner list per blank, in order)\n{"t":"sa","q":"...","k":["marking point",...],"e":"..."}';
    maxTok = 4000;
  } else if (kind === 'explain') {
    var eq = clip(req.question, 3000).trim(), emode = String(req.mode || ''), eprev = clip(req.prev, 3000);
    var eimg = String(req.image || '').replace(/^data:image\/[a-z]+;base64,/, '');
    if (eimg && (eimg.length > 2800000 || !/^[A-Za-z0-9+\/=]+$/.test(eimg))) fail('bad_input', 'That photo is too large or could not be read. Try another.');
    if (!eq && !eimg) fail('bad_input', 'Type your question or add a photo first.');
    var ectx = clip(req.context, 3500);
    prompt = 'A 200-level (second-year preclinical) MBBS student in Nigeria asks for help understanding something.\nSubject: ' + subject + '.\nWhere it comes from: ' + clip(req.where, 200) + '.\n' +
      (ectx ? 'Related content from his study app:\n<<<\n' + ectx + '\n>>>\n' : '') +
      (eimg ? 'He has attached a photo of a page, paragraph or diagram from his textbook or notes. Read the relevant part of the photo.\n' : '') +
      'His question:\n<<<\n' + (eq || 'Please explain the attached photo.') + '\n>>>\n\n' +
      'Explain clearly in plain English at his level. Start with the core idea in one or two sentences, then explain step by step, using a simple comparison where it helps. End with one short line on why it matters (clinically or for exams) when that is useful. Keep it under 250 words. Use short paragraphs; you may put key terms in **bold**; no headings. Explain in your own words; do not copy long passages from any textbook. If the photo cannot be read, say so briefly.' +
      (emode === 'simpler' ? '\n\nYour previous explanation was:\n<<<\n' + eprev + '\n>>>\nThe student still finds it hard. Explain it again more simply, as if to a first-year student, in under 150 words, using an everyday comparison.' :
       emode === 'example' ? '\n\nYour previous explanation was:\n<<<\n' + eprev + '\n>>>\nNow give one concrete example or analogy (everyday life in Nigeria is welcome) and, if it helps, a short clinical example, in under 180 words.' : '');
    if (eimg) prompt = [{ type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: eimg } }, { type: 'text', text: prompt }];
    maxTok = 1500;
  } else fail('bad_input', 'Unknown AI tool.');

  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': apiKey(), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: String(setting('Model') || 'claude-sonnet-5-5'), max_tokens: maxTok, system: SYSTEM, messages: [{ role: 'user', content: prompt }] })
  });
  var code = res.getResponseCode(), body = res.getContentText(), j = {};
  try { j = JSON.parse(body); } catch (e) {}
  if (code !== 200) {
    var msg = (j.error && j.error.message) || '';
    if (code === 401) fail('ai', 'The API key is not valid. Check the Settings tab.');
    if (code === 429) fail('ai', 'The AI is busy. Try again in a minute.');
    if (/credit|billing|balance/i.test(msg)) fail('ai', 'The AI account has run out of credit.');
    fail('ai', 'The AI service had a problem (' + code + '). Try again later.');
  }
  var text = (j.content || []).filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('').trim();
  var inT = (j.usage && j.usage.input_tokens) || 0, outT = (j.usage && j.usage.output_tokens) || 0;
  var cost = inT / 1e6 * num(setting('Price per million input tokens (USD)'), 2) + outT / 1e6 * num(setting('Price per million output tokens (USD)'), 10);
  var log = book().getSheetByName(TAB_LOG);
  if (log) log.appendRow([new Date(), kind === 'mark' ? 'Marking' : kind === 'viva' ? 'Viva' : kind === 'quiz' ? 'Fresh questions' : kind === 'explain' ? (eimg ? 'Ask (photo)' : 'Ask') : 'Mnemonic', subject, inT, outT, Math.round(cost * 100000) / 100000]);

  if (!text) fail('ai', 'No answer came back (' + (j.stop_reason || 'unknown') + '). Please try again.');
  if (kind === 'mnemonic' || kind === 'quiz' || kind === 'explain') return { ok: true, text: text };
  if (kind === 'viva') {
    var vm = text.match(/\{[\s\S]*\}/), vj;
    try { vj = JSON.parse(vm[0]); } catch (e) { fail('ai', 'The examiner reply could not be read. Try again.'); }
    return { ok: true, verdict: String(vj.verdict || ''), feedback: String(vj.feedback || ''), next: String(vj.next || '') };
  }
  var m = text.match(/\{[\s\S]*\}/), parsed;
  try { parsed = JSON.parse(m[0]); } catch (e) { fail('ai', 'Could not read the marking. Try again.'); }
  return { ok: true, covered: (parsed.covered || []).map(function (x) { return !!x; }), feedback: String(parsed.feedback || '') };
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
