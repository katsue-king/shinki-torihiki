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
  /* アイフォン用の案内（2026-12-17 勝江さんの指示：福田さんのアイフォンに入れる）
     アイフォンには「入れられます」の合図が来ないので、共有ボタンからの入れ方を大きく出す */
  var ua=navigator.userAgent||'';
  var ios=/iPhone|iPad|iPod/.test(ua)||(/Macintosh/.test(ua)&&navigator.maxTouchPoints>1);
  if(ios){
    var showIos=function(){
      if(bar)return;
      bar=document.createElement('div');bar.id='instBar';
      bar.style.cssText='margin:10px 12px 0;padding:16px 14px;border-radius:14px;background:#1f6b4f;color:#fff;font-size:19px;line-height:1.6;box-shadow:0 2px 6px rgba(0,0,0,.2)';
      bar.innerHTML='<b style="font-size:21px">&#x1F4F2; このアイフォンにアプリを入れる</b>'
        +'<ol style="margin:8px 0 0;padding-left:1.4em">'
        /* アイオーエス27からは、共有はアドレスのすぐ左の「≡」の中（2026-12-25） */
        +(Number((ua.match(/Version\/(\d+)/)||[])[1]||0)>=27&&/iPhone/.test(ua)?'<li>下の<b>アドレスのすぐ左の「≡」</b>を押し、<b>「共有」</b>を押す</li>':'<li>画面の<b>共有ボタン</b>（四角に上向きの矢印 &#x2B06;&#xFE0E;）を押す。無い時は<b>「…」</b>の中の<b>「共有」</b></li>')
        +'<li>下へすべらせて<b>「ホーム画面に追加」</b>を押す</li>'
        +'<li>右上の<b>「追加」</b>を押す</li>'
        +'<li>ホーム画面にできた<b>「'+name()+'」のアイコン</b>から開き、<b>合言葉をもう一度入れる</b></li>'
        +'</ol>'
        +'<div style="font-size:15px;margin-top:6px">通知のボタンは、アイコンから開いたときに出ます</div>';
      var h=document.querySelector('header');
      if(h&&h.parentNode)h.parentNode.insertBefore(bar,h.nextSibling);else document.body.insertBefore(bar,document.body.firstChild);
    };
    if(document.body)showIos();else document.addEventListener('DOMContentLoaded',showIos);
    return;
  }
  window.addEventListener('beforeinstallprompt',function(e){e.preventDefault();ev=e;if(document.body)show();else document.addEventListener('DOMContentLoaded',show);});
  window.addEventListener('appinstalled',function(){if(bar){bar.innerHTML='&#x2705; 入れました。ホーム画面のアイコンから開いてください';bar.style.background='#2e7d32';}});
})();
