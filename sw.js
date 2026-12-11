const CACHE_NAME = 'kopi-jiwara-ecosystem-v24';
const PRECACHE_ASSETS = [
  './',
  './index.html',
  './executive.html',
  './manifest.json',
  './manifest-executive.json',
  './icon-192.png',
  './icon-512.png',
  './icon-exec-192.png',
  './icon-exec-512.png'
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
        keys
          .filter(function (key) { return key !== CACHE_NAME; })
          .map(function (key) { return caches.delete(key); })
      );
    }).then(function () {
      return self.clients.claim();
    })
  );
});

self.addEventListener('fetch', function (event) {
  if (event.request.method !== 'GET') return;
  const reqUrl = event.request.url;
  // Jangan pernah cache API Google Apps Script
  if (reqUrl.indexOf('script.google.com') !== -1 || reqUrl.indexOf('script.googleusercontent.com') !== -1) {
    return;
  }

  event.respondWith(
    caches.match(event.request, { ignoreSearch: true }).then(function (cachedResponse) {
      const fetchPromise = fetch(event.request)
        .then(function (networkResponse) {
          if (networkResponse && networkResponse.status === 200) {
            const copy = networkResponse.clone();
            caches.open(CACHE_NAME).then(function (cache) {
              cache.put(event.request, copy);
            });
          }
          return networkResponse;
        })
        .catch(function () {
          return cachedResponse;
        });

      return cachedResponse || fetchPromise;
    })
  );
});
