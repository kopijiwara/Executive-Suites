const CACHE_NAME = 'kopi-jiwara-ecosystem-v27';
const PRECACHE_ASSETS = [
  './',
  './index.html',
  './assets/icon-192.png',
  './assets/icon-512.png',
  './assets/icon-exec-192.png',
  './assets/icon-exec-512.png',
  './pos/index.html',
  './pos/manifest.json',
  './executive/index.html',
  './executive/manifest-executive.json',
  './executive/manifest-finance.json',
  './executive/manifest-ops.json',
  './executive/manifest-marketing.json',
  './executive/manifest-hr.json'
];
self.addEventListener('install', function (event) {
  event.waitUntil(
    caches.open(CACHE_NAME).then(function (cache) {
      return Promise.all(
        PRECACHE_ASSETS.map(function (url) {
          return cache.add(url).catch(function () {});
        })
      );
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(
        keys.filter(function (k) { return k !== CACHE_NAME; }).map(function (k) { return caches.delete(k); })
      );
    })
  );
  self.clients.claim();
});

self.addEventListener('fetch', function (event) {
  const req = event.request;
  if (req.method !== 'GET') return;

  // Jangan cache API Google Apps Script agar data transaksi selalu real-time
  if (req.url.includes('script.google.com') || req.url.includes('script.googleusercontent.com')) {
    return;
  }

  event.respondWith(
    fetch(req)
      .then(function (networkRes) {
        if (networkRes && networkRes.status === 200 && networkRes.type === 'basic') {
          const copy = networkRes.clone();
          caches.open(CACHE_NAME).then(function (cache) { cache.put(req, copy); });
        }
        return networkRes;
      })
      .catch(function () {
        return caches.match(req).then(function (cached) {
          return cached || caches.match('./index.html');
        });
      })
  );
});
