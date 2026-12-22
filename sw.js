// 페이지 파일만 휴대폰에 저장해 두고, 인터넷이 되면 새 버전으로 바꾼다.
// 구글 시트 요청(다른 주소)과 POST는 건드리지 않는다. 오래된 장부를 보여 주지 않기 위해서다.
const CACHE = 'exchange-ledger-v10';
const FILES = ['./', 'index.html', 'manifest.json', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', e => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))));
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  // 브라우저 캐시를 건너뛰고 항상 최신 파일을 받는다 (실패하면 저장해 둔 파일).
  e.respondWith(fetch(e.request, { cache: 'no-cache' }).then(r => {
    const copy = r.clone();
    caches.open(CACHE).then(c => c.put(e.request, copy));
    return r;
  }).catch(() => caches.match(e.request)));
});
