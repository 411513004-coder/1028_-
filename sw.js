// 花蓮生活探索地圖 - Service Worker (支援離線快取與 PWA 手機/電腦安裝)
const CACHE_NAME = 'hualien-map-cache-v1';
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
  // 對於地圖瓦片等外部請求優先使用網路，快取為後備；本地資源優先快取
  event.respondWith(
    caches.match(event.request).then((cachedResponse) => {
      if (cachedResponse) {
        return cachedResponse;
      }
      return fetch(event.request).then((networkResponse) => {
        // 如果是有效請求且非 chrome-extension 則考慮快取
        if (event.request.method === 'GET' && networkResponse && networkResponse.status === 200) {
          // 只快取同源或常用圖資資源
          if (event.request.url.startsWith(self.location.origin)) {
            const responseClone = networkResponse.clone();
            caches.open(CACHE_NAME).then((cache) => {
              cache.put(event.request, responseClone);
            });
          }
        }
        return networkResponse;
      }).catch(() => {
        // 離線回退
        return caches.match('./index.html');
      });
    })
  );
});
