/* 社長手帳の入り口：電波が無い時に、入り口の画面だけを出す。印と数は、ここには残さない */
var N='shacho-2',F=['index.html','icon-180.png'];
self.addEventListener('install',function(e){self.skipWaiting();e.waitUntil(caches.open(N).then(function(c){return c.addAll(F);}));});
self.addEventListener('activate',function(e){e.waitUntil(caches.keys().then(function(k){return Promise.all(k.filter(function(x){return x.indexOf('shacho-')===0&&x!==N;}).map(function(x){return caches.delete(x);}));}).then(function(){return self.clients.claim();}));});
self.addEventListener('fetch',function(e){
  var u=new URL(e.request.url);if(u.origin!==location.origin)return;
  if(/\/icon-180\.png$/.test(u.pathname)){e.respondWith(caches.match('icon-180.png').then(function(r){return r||fetch('icon-180.png');}));return;}
  if(e.request.mode!=='navigate')return;
  // しまってある入り口をすぐ出し、裏で新しい物を取って次に使う
  function toru(){return fetch('index.html',{cache:'no-cache'}).then(function(r){if(!r.ok)throw 0;var c=r.clone();return caches.open(N).then(function(x){return x.put('index.html',c);}).then(function(){return r;});});}
  var aru=caches.match('index.html');
  e.respondWith(aru.then(function(r){return r||toru();}));
  e.waitUntil(aru.then(function(r){if(r)return new Promise(function(k){setTimeout(k,2000);}).then(toru).catch(function(){});}));
});
