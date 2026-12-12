// 花蓮生活探索地圖 - Service Worker (支援離線快取與 PWA 手機/電腦安裝)
const CACHE_NAME = 'hualien-map-cache-v2';
const ASSETS_TO_CACHE = [
  './',
  './index.html',
  './css/style.css',
  './js/app.js',
  './data.js',
  './manifest.json',
  './img/icon-192.png',
  './img/icon-512.png',
  './img/mascot/mascot_main.png',
  './img/mascot/mascot_explorer.png',
  './img/mascot/mascot_thumbsup.png',
  './img/mascot/mascot_curious.png',
  './img/mascot/mascot_cozy.png',
  './img/mascot/mascot_foodie.png',
  './audio/bgm_cafe.wav',
  './audio/bgm_ocean.wav',
  './audio/bgm_nature.wav',
  './audio/bgm_piano.wav'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      console.log('[Service Worker] Caching core assets...');
      return cache.addAll(ASSETS_TO_CACHE);
    }).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) => {
      return Promise.all(
        keys.map((key) => {
          if (key !== CACHE_NAME) {
            console.log('[Service Worker] Removing old cache', key);
            return caches.delete(key);
          }
        })
      );
    }).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;

  const requestUrl = new URL(event.request.url);
  const isSameOrigin = requestUrl.origin === self.location.origin;
  const isCodeOrData =
    isSameOrigin &&
    (event.request.mode === 'navigate' ||
      /\.(html|js|css|json)$/i.test(requestUrl.pathname) ||
      requestUrl.pathname.endsWith('/'));

  // 程式碼、網頁與 data.js 採 Network-First，確保資料更新後重新整理即可看到最新版
  if (isCodeOrData) {
    event.respondWith(
      fetch(event.request)
        .then((networkResponse) => {
          if (networkResponse && networkResponse.status === 200) {
            const responseClone = networkResponse.clone();
            caches.open(CACHE_NAME).then((cache) => {
              cache.put(event.request, responseClone);
            });
          }
          return networkResponse;
        })
        .catch(() => {
          return caches.match(event.request).then((cached) => cached || caches.match('./index.html'));
        })
    );
    return;
  }

  // 圖片與音樂採 Cache-First，外部地圖圖磚優先網路
  event.respondWith(
    caches.match(event.request).then((cachedResponse) => {
      if (cachedResponse) {
        return cachedResponse;
      }
      return fetch(event.request).then((networkResponse) => {
        if (networkResponse && networkResponse.status === 200 && isSameOrigin) {
          const responseClone = networkResponse.clone();
          caches.open(CACHE_NAME).then((cache) => {
            cache.put(event.request, responseClone);
          });
        }
        return networkResponse;
      });
    })
  );
});
