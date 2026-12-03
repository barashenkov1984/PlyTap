const CACHE_NAME = 'plytap-app-v10';

const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './plytap-settings.js',
  './plytap-db.js',
  './plytap-charts.js',
  './plytap-pdf-report.js',
  './plytap-monthly-excel.js',
  './plytap-archive.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-512-maskable.png',

  // Локальные библиотеки и оформление
  './vendor/tailwindcss.js',
  './vendor/exceljs.min.js',
  './vendor/jspdf.umd.min.js',
  './vendor/html2canvas.min.js',
  './vendor/phosphor.css',
  './vendor/fonts.css'
];

// Установка новой версии
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(
        APP_SHELL.map((url) =>
          new Request(url, { cache: 'reload' })
        )
      ))
      .then(() => self.skipWaiting())
  );
});

// Активация: удаляем старые версии кэша (v1 и ниже) и сразу активируем новый кэш
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) => {
      return Promise.all(
        keys
          .filter((key) => key.startsWith('plytap-app-') && key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      );
    }).then(() => self.clients.claim())
  );
});

// Перехват запросов: СНАЧАЛА КЭШ, ПОТОМ СЕТЬ
self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;

  event.respondWith(
    caches.open(CACHE_NAME).then((cache) => {
      return cache.match(event.request).then((cachedResponse) => {
        // 1. Если файл есть в актуальном кэше — отдаем его (работает офлайн)
        if (cachedResponse) {
          return cachedResponse;
        }

        // 2. Если файла нет в кэше — идем в сеть и кэшируем на лету
        return fetch(event.request).then((networkResponse) => {
          if (!networkResponse || networkResponse.status !== 200) {
            return networkResponse;
          }
          cache.put(event.request, networkResponse.clone());
          return networkResponse;
        }).catch(() => {
          // 3. Если нет сети и нет в кэше для навигации — отдаем index.html
          if (event.request.mode === 'navigate') {
            return cache.match('./index.html');
          }
        });
      });
    })
  );
});