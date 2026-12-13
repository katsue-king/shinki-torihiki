/* このスマホにアプリを入れるボタン（2026-12-11 勝江さんの指示：ケーブルでつないだその人のスマホに、その人専用のアプリを入れる）
   クロームが「入れられます」と言ってきたら、画面のいちばん上に大きなボタンを出す。押すとホーム画面にアイコンが置かれる。
   合言葉はこのスマホに記憶されているので、アイコンから開くといつもその人として開く。 */
(function(){
  var standalone=(window.matchMedia&&matchMedia('(display-mode: standalone)').matches)||navigator.standalone;
  if(standalone)return;
  var ev=null,bar=null;
  function name(){try{return document.title||'アプリ';}catch(e){return 'アプリ';}}
  function show(){
    if(bar||!ev)return;
    bar=document.createElement('button');bar.type='button';bar.id='instBar';
    bar.style.cssText='display:block;width:calc(100% - 24px);margin:10px 12px 0;padding:16px 14px;border:0;border-radius:14px;background:#1f6b4f;color:#fff;font-weight:700;font-size:20px;line-height:1.3;box-shadow:0 2px 6px rgba(0,0,0,.2)';
    bar.innerHTML='&#x1F4F2; このスマホにアプリを入れる<br><small style="font-size:15px;font-weight:400">押すとホーム画面に「'+name()+'」のアイコンが置かれます</small>';
    bar.onclick=function(){if(!ev)return;ev.prompt();ev.userChoice.then(function(c){if(c&&c.outcome==='accepted'){bar.innerHTML='&#x2705; 入れました。ホーム画面のアイコンから開いてください';bar.style.background='#2e7d32';ev=null;}});};
    var h=document.querySelector('header');
    if(h&&h.parentNode)h.parentNode.insertBefore(bar,h.nextSibling);else document.body.insertBefore(bar,document.body.firstChild);
  }
  window.addEventListener('beforeinstallprompt',function(e){e.preventDefault();ev=e;if(document.body)show();else document.addEventListener('DOMContentLoaded',show);});
  window.addEventListener('appinstalled',function(){if(bar){bar.innerHTML='&#x2705; 入れました。ホーム画面のアイコンから開いてください';bar.style.background='#2e7d32';}});
})();
