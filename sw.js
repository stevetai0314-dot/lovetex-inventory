// 盤點系統 Service Worker：讓頁面在沒網路時也能打開
// 更新前端後，把版本號 +1，手機下次連網會自動換新版
const CACHE = 'inventory-v4';
const SHELL = ['./', './index.html', './manifest.json', './icon.svg'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const req = e.request;
  // 只處理自己網站的 GET；Apps Script API 不攔截
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;

  // 有網路 → 拿最新版並更新快取；沒網路或 4 秒沒回應 → 用快取
  e.respondWith((async () => {
    const cache = await caches.open(CACHE);
    try {
      const net = await Promise.race([
        fetch(req),
        new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), 4000))
      ]);
      if (net && net.ok) cache.put(req, net.clone());
      return net;
    } catch (err) {
      return (await cache.match(req, { ignoreSearch: true })) ||
             (req.mode === 'navigate' ? cache.match('./index.html') : Response.error());
    }
  })());
});
