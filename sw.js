// Slate service worker: makes the app work offline and quietly picks up new versions.
// Bump VERSION whenever the app files change.
const VERSION = 'slate-71';
const FILES = ['./', './index.html', './manifest.webmanifest', './icons/icon-48.png', './icons/icon-192.png', './icons/icon-512.png', './icons/maskable-512.png', './icons/carousel-logo.png', './vendor/pdfjs/pdf.min.mjs', './vendor/pdfjs/pdf.worker.min.mjs', './vendor/pdf-lib.min.js', './vendor/html-to-image.js'];

self.addEventListener('install', e => {
  // fetch past the browser's own cache, so a new version always gets the newest files
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// Serve from the cache straight away (fast, works offline) and refresh the cache from the web in the background,
// so an update you've uploaded is used the next time Slate opens.
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(caches.open(VERSION).then(async cache => {
    const key = req.mode === 'navigate' ? './index.html' : req;
    const hit = await cache.match(key, { ignoreSearch: true });
    const fresh = fetch(req).then(res => { if (res.ok) cache.put(key, res.clone()); return res; }).catch(() => hit);
    return hit || fresh;
  }));
});
