const CACHE_NAME = 'asset-stats-v5';
const ASSETS_TO_CACHE = [
    './',
    './index.html',
    './us.html',
    './styles.css',
    './script.js',
    './icon.svg',
    './manifest.json',
    'https://cdn.jsdelivr.net/npm/remixicon@3.5.0/fonts/remixicon.css',
    'https://cdn.jsdelivr.net/npm/chart.js@4.6.2/dist/chart.umd.min.js',
    'https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.0.0/dist/chartjs-plugin-datalabels.min.js',
    'https://cdnjs.cloudflare.com/ajax/libs/PapaParse/5.4.1/papaparse.min.js'
];

// 安裝事件：快取核心靜態資源
self.addEventListener('install', (event) => {
    self.skipWaiting();
    event.waitUntil(
        caches.open(CACHE_NAME).then((cache) => {
            return cache.addAll(ASSETS_TO_CACHE);
        })
    );
});

// 啟用事件：清理舊版本快取
self.addEventListener('activate', (event) => {
    event.waitUntil(
        caches.keys()
            .then((cacheNames) => {
                return Promise.all(
                    cacheNames.map((cacheName) => {
                        if (cacheName !== CACHE_NAME) {
                            return caches.delete(cacheName);
                        }
                    })
                );
            })
            .then(() => self.clients.claim())
    );
});

// 攔截請求：動態 CSV 走網路優先，靜態資源走 Stale-While-Revalidate
self.addEventListener('fetch', (event) => {
    const url = new URL(event.request.url);

    // 忽略非 HTTP(S) 協定（例如瀏覽器擴充功能）
    if (!url.protocol.startsWith('http')) {
        return;
    }

    // 動態 Google Sheets CSV 資料 -> 網路優先，不寫入 SW 快取（改由前端記憶體與 sessionStorage 管理）
    if (url.href.includes('docs.google.com') || url.href.includes('output=csv')) {
        event.respondWith(
            fetch(event.request).catch(() => {
                return new Response('', { status: 408, statusText: 'Offline' });
            })
        );
        return;
    }

    // 靜態資源 -> Stale-While-Revalidate
    event.respondWith(
        caches.match(event.request).then((cachedResponse) => {
            const fetchPromise = fetch(event.request)
                .then((networkResponse) => {
                    // 同時允許同源 (basic) 與跨網域 CDN (cors) 資源更新快取
                    if (
                        networkResponse &&
                        networkResponse.status === 200 &&
                        (networkResponse.type === 'basic' || networkResponse.type === 'cors')
                    ) {
                        const responseToCache = networkResponse.clone();
                        caches.open(CACHE_NAME).then((cache) => {
                            cache.put(event.request, responseToCache);
                        });
                    }
                    return networkResponse;
                })
                .catch(() => cachedResponse);

            return cachedResponse || fetchPromise;
        })
    );
});
