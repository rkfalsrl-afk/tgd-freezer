/* =========================================================
   태극당 냉동실 — 서비스 워커 (알림 + 오프라인 캐시)
   ---------------------------------------------------------
   [알림]  기존 알림 전용 동작을 그대로 유지한다.
     - 서버(갈민기 님 쪽 Code.gs)가 보내는 형태:
         { "title": "...", "body": "...", "url": "./", "tag": "req-Q012" }
     - 규격서: taegeukdang-notify-contract.md
   [오프라인]  v4 sw.js 의 정적 자산 캐시를 다시 합쳤다.
     - 동일 출처의 정적 자산만 network-first + 캐시 폴백:
         ./  ./index.html  ./manifest.webmanifest  ./icon-192.png  ./icon-512.png
     - script.google.com 등 외부(Apps Script /exec, POST) 요청은
       절대 가로채지도, 캐시하지도 않는다.
   ========================================================= */
'use strict';

var CACHE_NAME = 'tgd-freezer-v9.28-20261222-pwa';
var CACHE_PREFIX = 'tgd-freezer-';   // 같은 github.io 출처의 다른 앱 캐시는 지우지 않는다

var BASE = self.location.href.replace(/sw\.js(\?.*)?$/, '');
function abs(p) { return new URL(p, BASE).href; }

var BASE_PATH = new URL(BASE).pathname;          // 예: /tgd-freezer/
var INDEX_URL = abs('index.html');

/* 알림으로 열 주소를 이 앱 범위(/tgd-freezer/) 안으로 맞춘다 — 다른 앱 경로면 이 앱 첫 화면으로 */
function scopeUrl(raw) {
  var u;
  try { u = new URL(raw || './', BASE); } catch (e) { return INDEX_URL; }
  if (u.origin !== self.location.origin) return INDEX_URL;
  if (u.pathname.indexOf(BASE_PATH) !== 0) return INDEX_URL;
  return u.href;
}

/* 미리 받아 둘 정적 자산 (index.html 은 './' 와 같은 파일이라 한 번만 저장) */
var ASSETS = ['./index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png'];

/* 이 워커가 관리하는 정적 자산이면 캐시 키(절대 URL)를, 아니면 null 을 준다 */
function assetKey(url) {
  if (url.origin !== self.location.origin) return null;
  if (url.pathname.indexOf(BASE_PATH) !== 0) return null;
  var tail = url.pathname.slice(BASE_PATH.length);
  if (tail === '' || tail === 'index.html') return INDEX_URL;
  if (tail === 'manifest.webmanifest' || tail === 'icon-192.png' || tail === 'icon-512.png') return abs(tail);
  return null;
}

/* network-first: 최신본을 먼저 받고, 실패(오프라인)하면 캐시로 */
function networkFirst(request, key, isNavigate) {
  return fetch(request).then(function (res) {
    if (res && res.status === 200 && (res.type === 'basic' || res.type === 'default')) {
      var copy = res.clone();
      caches.open(CACHE_NAME).then(function (cache) {
        return cache.put(key, copy);
      }).catch(function () {});
    }
    return res;
  }).catch(function () {
    return caches.match(key, { ignoreSearch: true }).then(function (hit) {
      if (hit) return hit;
      if (isNavigate && key !== INDEX_URL) return caches.match(INDEX_URL, { ignoreSearch: true });
      return Promise.reject(new Error('offline: ' + key));
    });
  });
}

/* ---------- install ---------- */
self.addEventListener('install', function (event) {
  event.waitUntil(
    caches.open(CACHE_NAME).then(function (cache) {
      return Promise.all(ASSETS.map(function (p) {
        return cache.add(new Request(abs(p), { cache: 'reload' })).catch(function () {});
      }));
    }).then(function () {
      return self.skipWaiting();
    }).catch(function () {
      return self.skipWaiting();
    })
  );
});

/* ---------- activate ---------- */
self.addEventListener('activate', function (event) {
  event.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.map(function (k) {
        if (k !== CACHE_NAME && k.indexOf(CACHE_PREFIX) === 0) return caches.delete(k);
        return null;
      }));
    }).then(function () {
      return (self.clients && self.clients.claim) ? self.clients.claim() : null;
    }).catch(function () {
      return (self.clients && self.clients.claim) ? self.clients.claim() : null;
    })
  );
});

/* ---------- fetch (오프라인) ---------- */
self.addEventListener('fetch', function (event) {
  var req = event && event.request;
  if (!req || req.method !== 'GET') return;          // POST 등은 손대지 않는다
  var url;
  try { url = new URL(req.url); } catch (e) { return; }
  if (url.origin !== self.location.origin) return;   // 구글 시트(Apps Script) 요청은 건드리지 않는다
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return;
  if (req.headers && req.headers.get && req.headers.get('range')) return; // 부분 요청은 그대로

  var key = assetKey(url);
  if (!key) return;                                  // 관리 대상이 아닌 경로는 브라우저 기본 동작

  var isNavigate = req.mode === 'navigate' || (req.destination === 'document');
  event.respondWith(networkFirst(req, key, isNavigate));
});

/* ---------- push (알림: 기존 동작 그대로) ---------- */
self.addEventListener('push', function (event) {
  var data = {};
  try {
    if (event.data) {
      if (typeof event.data.json === 'function') data = event.data.json() || {};
      else if (typeof event.data.text === 'function') data = { body: String(event.data.text() || '') };
    }
  } catch (e) {
    try { data = { body: String((event.data && event.data.text && event.data.text()) || '') }; } catch (e2) { data = {}; }
  }
  if (typeof data === 'string') data = { body: data };

  var title = data.title || '태극당 냉동실';
  var body = data.body || '';
  var url = scopeUrl(data.url || './');
  var opt = {
    body: body,
    tag: data.tag || 'tgd-notify',
    lang: 'ko',
    data: { url: url },
    renotify: !!data.renotify,
    requireInteraction: false,
    silent: false
  };
  if (data.icon) opt.icon = data.icon;
  if (data.badge) opt.badge = data.badge;

  event.waitUntil(self.registration.showNotification(title, opt));
});

/* ---------- notificationclick (알림: 기존 동작 그대로) ---------- */
self.addEventListener('notificationclick', function (event) {
  try { event.notification.close(); } catch (e) {}
  var url = scopeUrl((event.notification && event.notification.data && event.notification.data.url) || './');
  event.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (list) {
      var target = null, scope = (self.registration && self.registration.scope) || '';
      for (var i = 0; i < list.length; i++) {
        var c = list[i];
        if (!c || !c.url) continue;
        if (!scope || c.url.indexOf(scope) === 0) { target = c; break; }
      }
      if (target) {
        try {
          if (target.navigate && url && target.url !== url) target.navigate(url);
        } catch (e) {}
        return target.focus ? target.focus() : null;
      }
      return self.clients.openWindow ? self.clients.openWindow(url) : null;
    })
  );
});
