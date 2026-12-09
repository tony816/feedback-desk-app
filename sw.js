// 오프라인에서도 열리게 앱 파일을 기기에 담아 둔다. 사용자가 넣은 내용은 여기 오지 않는다.
const VERSION = 'desk-v10';
const SHELL = [
  './', 'index.html', 'style.css', 'app.js', 'segment.js', 'loaders.js', 'store.js', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png', 'sample/sample.pdf',
  'vendor/marked.esm.js', 'vendor/purify.es.mjs', 'vendor/mammoth.browser.min.js',
  'vendor/pdfjs/pdf.min.mjs', 'vendor/pdfjs/pdf.worker.min.mjs',
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(VERSION).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k)))).then(() => self.clients.claim())
  );
});

// 앱 파일: 먼저 새로 받아 보고, 안 되면(오프라인) 담아 둔 것을 쓴다. PDF 글꼴표(cmaps)는 처음 쓸 때 담는다.
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  e.respondWith(
    fetch(e.request)
      .then((res) => {
        if (res.ok) { const copy = res.clone(); caches.open(VERSION).then((c) => c.put(e.request, copy)); }
        return res;
      })
      .catch(() => caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || caches.match('index.html')))
  );
});
