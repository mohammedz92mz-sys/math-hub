// يحفظ واجهة الموقع على الجهاز لتفتح بسرعة. البيانات نفسها (Apps Script) لا تُحفظ هنا أبدًا.
const VERSION = 'v11';
const SHELL = 'shell-' + VERSION;
const ASSETS = ['./', './index.html', './styles.css', './logo.png', './manifest.webmanifest',
  './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'];
const CDN = /^https:\/\/(unpkg\.com|fonts\.googleapis\.com|fonts\.gstatic\.com)\//;

self.addEventListener('install', e => {
  e.waitUntil(caches.open(SHELL).then(c => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== SHELL && k !== 'cdn-' + VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // الصفحة نفسها: من الشبكة أولًا لتصل التحديثات فورًا، ومن الجهاز عند انقطاع الإنترنت
  if (req.mode === 'navigate') {
    e.respondWith(fetch(req).then(res => {
      const copy = res.clone();
      caches.open(SHELL).then(c => c.put('./index.html', copy));
      return res;
    }).catch(() => caches.match('./index.html')));
    return;
  }

  // ملفات الموقع الثابتة: من الجهاز فورًا، مع تحديثها في الخلفية
  if (url.origin === self.location.origin) {
    e.respondWith(caches.open(SHELL).then(c => c.match(req).then(hit => {
      const net = fetch(req).then(res => { if (res.ok) c.put(req, res.clone()); return res; }).catch(() => hit);
      return hit || net;
    })));
    return;
  }

  // الخطوط والأيقونات من المكتبات العامة
  if (CDN.test(req.url)) {
    e.respondWith(caches.open('cdn-' + VERSION).then(c => c.match(req).then(hit => hit || fetch(req).then(res => {
      if (res.ok || res.type === 'opaque') c.put(req, res.clone());
      return res;
    }))));
  }
  // أي شيء آخر (البيانات من Google) يمر مباشرة دون حفظ
});
