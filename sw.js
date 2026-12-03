// 나의 가계부 — iOS PWA 오프라인 앱 셸 캐시 Service Worker
const SHELL_CACHE = 'ledger-app-shell-v17-mealsale';
const SHELL_ASSETS = ['./', './index.html', './icon.png'];

self.addEventListener('install', function (event) {
  event.waitUntil(
    caches.open(SHELL_CACHE).then(function (cache) {
      return cache.addAll(SHELL_ASSETS).catch(function () {});
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(
        keys.map(function (k) {
          if (k !== SHELL_CACHE) return caches.delete(k);
        })
      );
    }).then(function () {
      return self.clients.claim();
    })
  );
});

self.addEventListener('fetch', function (event) {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // Google Apps Script API 등 외부 요청은 캐시하지 않고 그대로 통과
  if (url.origin !== self.location.origin) return;

  // 같은 도메인(index.html, icon.png): 캐시 즉시 반환 + 백그라운드 최신본 갱신 (Stale-While-Revalidate)
  event.respondWith(
    caches.open(SHELL_CACHE).then(function (cache) {
      return cache.match(req).then(function (cached) {
        const networkFetch = fetch(req).then(function (res) {
          if (res && res.ok) {
            cache.put(req, res.clone());
          }
          return res;
        }).catch(function () {
          return cached;
        });
        return cached || networkFetch;
      });
    })
  );
});
