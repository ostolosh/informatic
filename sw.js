/* Інформатика 5–11: робота без інтернету (service worker застосунку).
   Сторінку щоразу беремо з мережі, щоб одразу бачити оновлення сайту; якщо мережі немає
   або вона не відповідає 4 секунди — показуємо збережену копію.
   Значки й опис застосунку — так само: спершу мережа, без неї — збережена копія.
   Шрифти Google зберігаються після першого завантаження.
   Запити до інших сайтів (Google Диск, Google Таблиця) не чіпаємо.
   Якщо змінюється список CORE, збільште VERSION. */
var VERSION = 'v1';
var CACHE = 'inf511-' + VERSION;
var FONTS = 'inf511-fonts';
var PAGE = new URL('./', self.registration.scope).href;
var CORE = ['./', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png',
  'icons/maskable-192.png', 'icons/maskable-512.png', 'icons/apple-touch-icon.png'];
var WAIT = 4000;

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) {
    return c.addAll(CORE.map(function (u) { return new Request(u, { cache: 'reload' }); }));
  }).then(function () { return self.skipWaiting(); }));
});

self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k.indexOf('inf511-') === 0 && k !== CACHE && k !== FONTS; })
      .map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var url = new URL(req.url);
  if (url.origin === self.location.origin) {
    if (req.mode === 'navigate') e.respondWith(page(e));
    else e.respondWith(netFirst(req));
  } else if (url.hostname === 'fonts.gstatic.com') e.respondWith(cacheFirst(req));
  else if (url.hostname === 'fonts.googleapis.com') e.respondWith(staleWhileRevalidate(req));
});

// сторінка: мережа (з перевіркою, чи не змінився файл), а без неї — збережена копія
function page(e) {
  var net = fetch(e.request, { cache: 'no-cache' });
  e.waitUntil(net.then(function (res) {
    if (!res.ok || res.type !== 'basic') return;
    var copy = res.clone();
    return caches.open(CACHE).then(function (c) { return c.put(PAGE, copy); });
  }).catch(function () {}));
  var slow = new Promise(function (done) { setTimeout(done, WAIT); });
  return Promise.race([net.catch(function () { return null; }), slow.then(function () { return null; })]).then(function (res) {
    if (res && (res.ok || res.type === 'opaqueredirect')) return res;
    return caches.match(PAGE).then(function (hit) { return hit || res || net; });
  });
}

function netFirst(req) {
  return fetch(req).then(function (res) {
    if (res.ok) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(req, copy); }); }
    return res;
  }).catch(function () {
    return caches.match(req, { ignoreSearch: true }).then(function (hit) { return hit || Response.error(); });
  });
}

function cacheFirst(req) {
  return caches.open(FONTS).then(function (c) {
    return c.match(req).then(function (hit) {
      return hit || fetch(req).then(function (res) {
        if (res.ok || res.type === 'opaque') c.put(req, res.clone());
        return res;
      });
    });
  });
}

function staleWhileRevalidate(req) {
  return caches.open(FONTS).then(function (c) {
    return c.match(req).then(function (hit) {
      var net = fetch(req).then(function (res) {
        if (res.ok || res.type === 'opaque') c.put(req, res.clone());
        return res;
      });
      if (hit) { net.catch(function () {}); return hit; }
      return net;
    });
  });
}
