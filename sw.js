/* Service worker: lets the app install to the home screen and start fast.
 * - The app's own files: network first, so updates arrive; cache as fallback.
 * - The Python engine from the CDN: cache first (it never changes for a version).
 * - GitHub API calls (your data and token) are never cached. */
const CACHE = 'homefinance-v3';
const SHELL = ['./', './index.html', './style.css', './app.js', './bridge.py', './manifest.webmanifest',
  './icons/icon-192.png', './icons/icon-512.png', './icons/icon-180.png',
  './vendor/et_xmlfile-2.0.0-py3-none-any.whl', './vendor/openpyxl-3.1.5-py2.py3-none-any.whl'];

self.addEventListener('install', (event) => {
  event.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.hostname === 'api.github.com') return;

  if (url.hostname === 'cdn.jsdelivr.net') {
    event.respondWith(caches.open(CACHE).then(async (cache) => {
      const hit = await cache.match(req);
      if (hit) return hit;
      const res = await fetch(req);
      if (res.ok) cache.put(req, res.clone());
      return res;
    }));
    return;
  }

  if (url.origin === self.location.origin) {
    event.respondWith(fetch(req, { cache: 'no-cache' }).then((res) => {
      if (res.ok) {
        const copy = res.clone();
        caches.open(CACHE).then((c) => c.put(req, copy));
      }
      return res;
    }).catch(() => caches.match(req)));
  }
});
