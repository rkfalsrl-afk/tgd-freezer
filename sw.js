/* =========================================================
   태극당 냉동실 — 알림 전용 서비스 워커
   - 캐시·오프라인 저장은 하지 않는다(앱의 저장 구조를 건드리지 않기 위해). 알림만 한다.
   - 서버(갈민기 님 쪽 Code.gs)가 보내는 형태:
       { "title": "...", "body": "...", "url": "./", "tag": "req-Q012" }
   - 규격서: taegeukdang-notify-contract.md
   ========================================================= */
'use strict';

self.addEventListener('install', function () {
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil(
    (self.clients && self.clients.claim) ? self.clients.claim() : Promise.resolve()
  );
});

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
  var url = data.url || './';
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

self.addEventListener('notificationclick', function (event) {
  try { event.notification.close(); } catch (e) {}
  var url = (event.notification && event.notification.data && event.notification.data.url) || './';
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
