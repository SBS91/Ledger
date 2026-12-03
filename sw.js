// 나의 가계부 — iOS/Mac PWA 오프라인 앱 셸 캐시 Service Worker (v22 Network-First HTML)
const SHELL_CACHE = 'ledger-app-shell-v22';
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
  if (url.origin !== self.location.origin) return;

  const isHtml = req.mode === 'navigate' || url.pathname.endsWith('/') || url.pathname.endsWith('.html');

  // HTML 문서: 네트워크 우선 (최신 업데이트 즉시 반영, 오프라인 시 캐시 폴백)
  if (isHtml) {
    event.respondWith(
      fetch(req, { cache: 'no-cache' }).then(function (res) {
        if (res && res.ok) {
          const clone = res.clone();
          caches.open(SHELL_CACHE).then(function (cache) { cache.put(req, clone); });
        }
        return res;
      }).catch(function () {
        return caches.match(req);
      })
    );
    return;
  }

  // 아이콘 등 정적 리소스: 캐시 우선 + 백그라운드 갱신
  event.respondWith(
    caches.open(SHELL_CACHE).then(function (cache) {
      return cache.match(req).then(function (cached) {
        const networkFetch = fetch(req).then(function (res) {
          if (res && res.ok) cache.put(req, res.clone());
          return res;
        }).catch(function () {
          return cached;
        });
        return cached || networkFetch;
      });
    })
  );
});
