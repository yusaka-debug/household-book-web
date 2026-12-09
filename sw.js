// オフライン用 Service Worker。アプリを更新したら VERSION を上げる
const VERSION = 'kkb-1.2.0';
const SHELL = ['./', 'index.html', 'css/app.css', 'css/kakeibo.css', 'js/app.js', 'js/data.js', 'js/calc.js', 'js/excel.js', 'js/links.js', 'js/import.js', 'js/loan.js',
  'js/sync.js', 'js/syncqr.js', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  // 同じドメインの別アプリ(年収計算表・のりもの維持費)のキャッシュは消さない
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k.startsWith('kkb-') && k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.hostname.endsWith('google.com') || url.hostname.endsWith('googleusercontent.com')) return;
  if (url.origin === location.origin) {
    e.respondWith(fetch(req, { cache: 'no-cache' }).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(req, copy)); }
      return res;
    }).catch(() => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match('index.html'))));
    return;
  }
  if (url.hostname === 'cdn.jsdelivr.net') {
    e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(req, copy)); }
      return res;
    })));
  }
});
