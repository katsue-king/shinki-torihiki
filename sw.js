/* 花梨 営業手帳：スマホを鳴らす通知の受け取り役（2026-12-07） */
var API = 'https://script.google.com/macros/s/AKfycbxhmF1yyM1WHMoPxTpy0WwhAjRyihEg6ayEUox88uUahafqHRHBz99_Q8pPKOdjYmiD/exec';
self.addEventListener('install', function () { self.skipWaiting(); });
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener('push', function (e) {
  e.waitUntil(
    self.registration.pushManager.getSubscription().then(function (sub) {
      if (!sub) return null;
      return fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ api: 'pushNext', args: [sub.endpoint] }) })
        .then(function (r) { return r.json(); }).then(function (j) { return j && j.ok ? j.result : null; }).catch(function () { return null; });
    }).then(function (m) {
      m = m || { title: '花梨 営業手帳', body: '新しいお知らせがあります。開いて確認してください', url: '' };
      return self.registration.showNotification(m.title || '花梨 営業手帳', {
        body: m.body || '', icon: 'icon-192.png', badge: 'icon-192.png', tag: 'clm-' + (m.t || Date.now()),
        renotify: true, requireInteraction: true, vibrate: [400, 200, 400, 200, 800], data: { url: m.url || '' }
      });
    })
  );
});
self.addEventListener('notificationclick', function (e) {
  e.notification.close();
  var url = (e.notification.data && e.notification.data.url) || './';
  e.waitUntil(self.clients.openWindow(url));
});
