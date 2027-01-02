// Service worker: aplikasi tetap terbuka cepat; selalu ambil versi terbaru bila online
const CACHE = 'iuran-202701021309';
const ASET = ['./', 'index.html', 'admin.html', 'pj.html', 'config.js', 'manifest.json', 'admin.webmanifest', 'pj.webmanifest',
  'icon-192.png', 'icon-512.png', 'icon-admin-192.png', 'icon-admin-512.png', 'apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASET)).catch(() => {})); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // data & foto selalu langsung dari server
  e.respondWith(fetch(e.request).then(r => {
    const salinan = r.clone(); caches.open(CACHE).then(c => c.put(e.request, salinan)); return r;
  }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
