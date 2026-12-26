const CACHE_NAME = 'kopi-jiwara-ecosystem-v29'; // Naikkan angka versi setiap rilis baru
const PRECACHE_ASSETS = [
  './',
  './index.html',
  './pos/',
  './pos/index.html',
  './pos/manifest.json',
  './executive/',
  './executive/index.html',
  './executive/manifest-executive.json',
  './assets/icon-192.png',
  './assets/icon-512.png',
  './assets/icon-exec-192.png',
  './assets/icon-exec-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) =>
        Promise.allSettled(
          PRECACHE_ASSETS.map((asset) =>
            cache.add(new Request(asset, { cache: 'reload' }))
          )
        )
      )
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) =>
        Promise.all(
          keys
            .filter((key) => key !== CACHE_NAME)
            .map((key) => caches.delete(key))
        )
      )
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return;

  // 1. Selalu lewati cache untuk API Google Apps Script agar sinkronisasi 2 arah real-time
  if (
    url.hostname.includes('script.google.com') ||
    url.hostname.includes('script.googleusercontent.com')
  ) {
    return;
  }

  // 2. Strategi NETWORK-FIRST khusus dokumen HTML agar pembaruan langsung tampil saat dibuka
  const isHtmlRequest =
    req.mode === 'navigate' ||
    (req.headers.get('accept') && req.headers.get('accept').includes('text/html'));

  if (isHtmlRequest) {
    event.respondWith(
      fetch(req)
        .then((networkResponse) => {
          if (networkResponse && networkResponse.status === 200 && url.origin === self.location.origin) {
            const copy = networkResponse.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, copy));
          }
          return networkResponse;
        })
        .catch(() =>
          caches.match(req).then((cached) => cached || caches.match(req, { ignoreSearch: true }))
        )
    );
    return;
  }

  // 3. Strategi STALE-WHILE-REVALIDATE untuk aset statis (ikon, manifest, dll.)
  event.respondWith(
    caches.match(req).then((cachedResponse) => {
      const fetchPromise = fetch(req)
        .then((networkResponse) => {
          if (networkResponse && networkResponse.status === 200 && url.origin === self.location.origin) {
            const copy = networkResponse.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, copy));
          }
          return networkResponse;
        })
        .catch(() => cachedResponse);

      return cachedResponse || fetchPromise;
    })
  );
});
