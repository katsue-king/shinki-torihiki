/* 花梨 配送の知らせ：配送員さんのスマホを鳴らす受け取り役（2026-12-16 勝江さんの指示「配送員さんにも通知を出す仕組みを作る」）
   営業手帳と同じ仕組み。知らせの中身は営業手帳のプログラム（pushNext）から取ってくる */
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
      m = m || { title: '花梨 配送の知らせ', body: '新しい知らせがあります。開いて見てください', url: '' };
      // 前の知らせを閉じて1通だけにする（たまるとスマホが音なしにするため。2026-12-16 営業手帳で確かめた）
      return self.registration.getNotifications().then(function (ns) { ns.forEach(function (n) { n.close(); }); }).catch(function () {}).then(function () {
        return self.registration.showNotification(m.title || '花梨 配送の知らせ', {
          body: m.body || '', icon: 'icon-192.png', badge: 'icon-192.png', tag: 'hs-' + (m.t || Date.now()),
          renotify: true, requireInteraction: true, vibrate: [400, 200, 400, 200, 800], data: { url: m.url || '' }
        });
      });
    })
  );
});
self.addEventListener('notificationclick', function (e) {
  e.notification.close();
  var url = (e.notification.data && e.notification.data.url) || './';
  e.waitUntil(self.clients.openWindow(url));
});
