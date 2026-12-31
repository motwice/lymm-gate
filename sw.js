// Offline cache: the app shell loads with no signal once opened online one time.
const CACHE = 'lymm-gate-v10';
const FILES = ['./', './index.html', './t.html', './app.css', './gate.js', './ticket.js',
  './config.js', './jsqr.js', './qrcode.js', './manifest.json', './icon-192.png', './icon-512.png',
  './brand/brand.css', './brand/logo.png', './brand/display.woff2', './brand/poster.jpg', './brand/mail6-full.jpg'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return; // API calls go straight to network
  // Cached copy answers instantly (weak signal at the gate); a fresh copy is fetched in the background for next time.
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then(cached => {
    const fresh = fetch(e.request).then(r => {
      if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); }
      return r;
    }).catch(() => cached || caches.match('./index.html'));
    return cached || fresh;
  }));
});
