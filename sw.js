// Medical Study Hub: keeps the app working offline.
// Files are served from the phone's cache first; fresh copies are fetched in the
// background when online, so updates appear the next time the app is opened.
const CACHE = 'study-hub-v10';
const CORE = ['./', 'index.html', 'config.js', 'xpl-phys.js', 'xpl-anat.js', 'xpl-embr.js', 'xpl-hist.js', 'xpl-bioc.js', 'manifest.json', 'icon-192.png', 'icon-512.png', 'icon-180.png',
  'three.min.js', 'literata-latin-400-normal.woff2', 'literata-latin-600-normal.woff2', 'literata-latin-700-normal.woff2'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(caches.open(CACHE).then(async cache => {
    const key = req.mode === 'navigate' ? 'index.html' : req;
    const hit = await cache.match(key, { ignoreSearch: true });
    const fresh = fetch(req).then(res => {
      if (res && res.ok) cache.put(key, res.clone());
      return res;
    }).catch(() => hit);
    if (hit) { e.waitUntil(fresh); return hit; }
    return fresh;
  }));
});
