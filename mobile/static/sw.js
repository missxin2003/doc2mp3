// Service Worker：只对静态资源做缓存；页面 HTML 与 API 永不缓存。
// 原因：分享链接带 sharecode 鉴权，缓存旧版 HTML 会导致界面陈旧（如声音列表不更新）。
const CACHE = 'd2m-static-v4';

self.addEventListener('install', e => {
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys =>
    Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))
  ).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  if (url.origin !== self.location.origin) return;
  // 页面导航、API、manifest 都不缓存——每次都取网络最新版
  if (e.request.mode === 'navigate') return;
  if (url.pathname.startsWith('/api/')) return;
  if (url.pathname === '/' || url.pathname.endsWith('.html')) return;
  if (url.pathname.endsWith('manifest.webmanifest')) return;
  // 其余静态资源（icon 等）：network-first，失败再回退缓存
  e.respondWith(
    fetch(e.request).then(res => {
      const copy = res.clone();
      caches.open(CACHE).then(c => c.put(e.request, copy)).catch(() => {});
      return res;
    }).catch(() => caches.match(e.request))
  );
});
