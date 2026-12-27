const CACHE = 'mini-soccer-v10';
const CORE = [
  './',
  './index.html',
  './manifest.webmanifest',
  './config.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/maskable-512.png',
  './icons/apple-touch-icon.png',
  './icons/favicon-32.png'
];

function safeCachePut(cacheName, request, response) {
  try {
    if (!response) return Promise.resolve();
    const copy = response.clone();
    return caches.open(cacheName)
      .then(cache => cache.put(request, copy))
      .catch(() => {});
  } catch (_) {
    return Promise.resolve();
  }
}

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE)
      .then(c => c.addAll(CORE))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(
        keys.filter(k => k !== CACHE).map(k => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // Halaman navigasi: coba jaringan dulu agar update cepat, fallback ke cache saat offline
  if (req.mode === 'navigate') {
    e.respondWith(
      fetch(req)
        .then(res => {
          if (res && res.ok) {
            safeCachePut(CACHE, './index.html', res);
          }
          return res;
        })
        .catch(() => caches.match('./index.html').then(hit => hit || caches.match('./')))
    );
    return;
  }

  // Aset lokal & Google Fonts: cache dulu, perbarui di belakang layar
  const isSameOrigin = url.origin === self.location.origin;
  const isGoogleFont = /fonts\.(googleapis|gstatic)\.com$/.test(url.hostname);

  if (isSameOrigin || isGoogleFont) {
    e.respondWith(
      caches.match(req).then(hit => {
        const net = fetch(req)
          .then(res => {
            if (res && (res.ok || res.type === 'opaque')) {
              safeCachePut(CACHE, req, res);
            }
            return res;
          })
          .catch(() => hit);

        return hit || net;
      })
    );
  }
});