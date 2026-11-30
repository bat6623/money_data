const CACHE_NAME = 'asset-stats-v11';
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

// 攔截請求：CSV 與自家檔案走網路優先，外部 CDN 走 Stale-While-Revalidate
self.addEventListener('fetch', (event) => {
    const url = new URL(event.request.url);

    // 忽略非 HTTP(S) 協定（例如瀏覽器擴充功能）
    if (!url.protocol.startsWith('http')) {
        return;
    }

    // 私人連線（Apps Script）與其他非 GET 請求一律直接走網路，不經過快取
    if (event.request.method !== 'GET' || url.hostname.endsWith('script.google.com') || url.hostname.endsWith('googleusercontent.com')) {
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

    // 自家檔案（頁面、程式、樣式）-> 網路優先，發佈新版後第一次開啟就是最新版；離線才用快取
    if (url.origin === self.location.origin) {
        event.respondWith(
            fetch(event.request, { cache: 'no-cache' })
                .then((networkResponse) => {
                    if (networkResponse && networkResponse.status === 200 && event.request.method === 'GET') {
                        const responseToCache = networkResponse.clone();
                        caches.open(CACHE_NAME).then((cache) => cache.put(event.request, responseToCache));
                    }
                    return networkResponse;
                })
                .catch(() => caches.match(event.request, { ignoreSearch: true }))
        );
        return;
    }

    // 外部 CDN（已固定版本號）-> Stale-While-Revalidate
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
