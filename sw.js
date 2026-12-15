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
      // 開いている営業手帳に「今鳴った」と伝える（差し戻しの赤い画面をすぐ出すため・2026-12-11）
      self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (cs) { cs.forEach(function (c) { c.postMessage({ t: 'push' }); }); });
      m = m || { title: '花梨 営業手帳', body: '新しいお知らせがあります。開いて確認してください', url: '' };
      // 2026-12-16 前の知らせが何通もたまると、スマホ（アンドロイド16）がまとめて「音なし」にすると見ている（勝江さんのスマホで確かめ中）。
      // 新しい知らせを出す前に、前の知らせを閉じて1通だけにする（中身は営業手帳の一覧に残っている）
      return self.registration.getNotifications().then(function (ns) { ns.forEach(function (n) { n.close(); }); }).catch(function () {}).then(function () {
      return self.registration.showNotification(m.title || '花梨 営業手帳', {
        body: m.body || '', icon: 'icon-192.png', badge: 'icon-192.png', tag: 'clm-' + (m.t || Date.now()),
        renotify: true, requireInteraction: true, vibrate: [400, 200, 400, 200, 800], data: { url: m.url || '' }
      });
      });
    })
  );
});
self.addEventListener('notificationclick', function (e) {
  e.notification.close();
  var url = (e.notification.data && e.notification.data.url) || './';
  // 営業手帳がもう開いていれば、それを前に出して差し戻しを確かめさせる（2026-12-11）
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (cs) {
    var mine = cs.filter(function (c) { return /index\.html|\/shinki-torihiki\/(\?|$)/.test(c.url) && /index\.html/.test(url); })[0];
    if (mine) { mine.postMessage({ t: 'push' }); return mine.focus(); }
    return self.clients.openWindow(url);
  }));
});
