const CACHE = 'school-search-v0815';
const CDN_CACHE = 'school-search-cdn-v1';
const CDN_HOSTS = ['cdnjs.cloudflare.com', 'cdn.jsdelivr.net'];
const ASSETS = ['./', './index.html', './app.js?v=0815', './manifest.webmanifest', './icon.svg'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  // 古い校内資料検索のキャッシュだけ消す（CDNのキャッシュは残す）
  e.waitUntil(caches.keys().then(keys => Promise.all(
    keys.filter(k => k.startsWith('school-search-') && k !== CACHE && k !== CDN_CACHE).map(k => caches.delete(k))
  )));
  self.clients.claim();
});

// 外部ライブラリ（PDF解析・OCR）は一度読めばオフラインでも使えるようキャッシュします。
// 資料の内容はこの経路を通りません（資料は端末内のIndexedDBにのみ保存）。
async function cdnFirst(request) {
  const cache = await caches.open(CDN_CACHE);
  const hit = await cache.match(request);
  if (hit) return hit;
  const response = await fetch(request);
  if (response.ok || response.type === 'opaque') {
    cache.put(request, response.clone()).catch(() => {});
  }
  return response;
}

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);
  if (CDN_HOSTS.includes(url.hostname)) {
    e.respondWith(cdnFirst(e.request));
    return;
  }
  if (url.origin !== self.location.origin) return;
  e.respondWith(
    fetch(e.request, { cache: 'no-cache' }).then(r => {
      if (r.ok) {
        const copy = r.clone();
        caches.open(CACHE).then(c => c.put(e.request, copy));
      }
      return r;
    }).catch(() => caches.match(e.request))
  );
});
