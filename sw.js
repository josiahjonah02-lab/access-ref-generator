const CACHE = 'access-ref-v6';
const ASSETS = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)));
});
self.addEventListener('fetch', e => {
  if (e.request.url.includes('/.netlify/functions/')) return; // don't cache API
  e.respondWith(caches.match(e.request).then(r => r || fetch(e.request)));
});
