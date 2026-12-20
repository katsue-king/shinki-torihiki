/** テスト：LINEに入力画面のリンクを送る（勝江さん宛） */
function sendTestLink() {
  linePush_('U_LINE_ID_HIDDEN', '【テスト】名刺の向きと現在地を足しました。\n①「名刺を撮る」：上で「横の名刺」「縦の名刺」を選び、枠に合わせて撮る。向きがちがえば写真の下の「向きを直す」\n②「現在地から会社を選ぶ」：まわりの会社が近い順に出ます（最初に位置情報の「許可」を押す）\n合言葉：TEST_AIKOTOBA_HIDDEN\n\n' + PAGES_URL + '?openExternalBrowser=1');
}
/** 画面の置き場所をGitHub Pagesに切りかえて、テストのリンクを送る */
function pagesOnAndSend() { PropertiesService.getScriptProperties().setProperty('PAGES_ON', '1'); sendTestLink(); }

/**
 * 新規取引申請書 スマホ入力アプリ（Google Apps Script）
 *
 * - 送信内容を、このスプレッドシートの「申請一覧」シートに1件1行で追加する
 * - 元のExcel雛形に書き込んだ申請書（.xlsx）を自動で作り、Driveに保存する（いつでも作り直し可）
 * - 特別食「有」の申請は、特別食カレンダー管理システムの「得意先マスタ」「納品容器」に登録する
 * - 「登録状況」が「デリ登録待ち」の行を、デリステーションへ登録する（事務所／Power Automate Desktop）
 *
 * 流れ：営業・ドライバーがスマホで入力 → 営業責任者が確認 → エリア長が承認（特別食システム登録）・配送部長に報告
 *       → 事務所が確認（得意先CDなど記入） → デリ登録待ち → デリステーションに入力して登録済
 * 合言葉は「担当者」シートで一人ずつ管理（名前・合言葉・役割・メール・有効）
 *
 * スクリプトプロパティ（初期設定で入れる）
 *   TEMPLATE_ID  : 元のExcel雛形（.xlsx のまま Drive に置いたもの）のファイルID
 *   OUT_FOLDER_ID: 申請書・写真を保存するフォルダのID
 *   SPECIAL_ID   : 特別食カレンダー管理システムのスプレッドシートID
 *   LINE_TOKEN   : LINE公式アカウント（Messaging API）のチャネルアクセストークン
 *
 * 知らせ方：担当者シートに「LINE ID」がある人はLINE、なければメール。
 * LINE IDは、本人がLINE公式アカウントを友だち追加して自分の合言葉を送ると自動で入る。
 */
const SHEET_NAME = '申請一覧';
const STAFF_SHEET = '担当者';
const FIXED_HEAD = ['受付番号', '受付日時', '登録状況', '申請者', 'エリア', '営業責任者確認', 'エリア長承認', '事務所確認', 'デリ登録', '差し戻し理由',
  '得意先CD', '登録日時', '申請書', '特別食システム',
  'ドライバー引継日', 'ドライバー配送開始日', 'ドライバー回収開始日'];
const NOTIFY_TO = ''; // 申請が来たらメールで知らせる宛先。空なら送らない
const SPECIAL_NEW_STATUS = '新規'; // 特別食システムに新しく登録するときの「状態」（確認後に「継続」へ）

const PAGES_URL = 'https://katsue-king.github.io/shinki-torihiki/'; // 画面の置き場所（GitHub Pages・水色の表示が出ない）
const APP_URL = 'https://script.google.com/macros/s/AKfycbxhmF1yyM1WHMoPxTpy0WwhAjRyihEg6ayEUox88uUahafqHRHBz99_Q8pPKOdjYmiD/exec'; // 本番の公開アドレス（通知のリンク用）
const LIST_ID = 'DRIVE_ID_HIDDEN'; // 新規取引申請 一覧
function ss_() { return SpreadsheetApp.openById(LIST_ID); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }

function doGet(e) {
  if (e && e.parameter && e.parameter.page === 'jimuping') { let out; try { out = jimuPing_(e.parameter.k); } catch (err) { out = { err: String(err && err.message || err) }; } return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON); } // 2026-12-15 事務所のパソコンの見張りが30秒ごとに新しい札を確かめる
  if (e && e.parameter && e.parameter.page === 'jimu') { const t = HtmlService.createTemplateFromFile('jimu'); t.K = JSON.stringify(String(e.parameter.k || '')).replace(/</g, '\\u003c'); return t.evaluate().setTitle('事務所手帳').addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); } // 事務所手帳（2026-12-15）
  if (e && e.parameter && e.parameter.page === 'miss') { const t = HtmlService.createTemplateFromFile('miss'); t.P = JSON.stringify({ k: e.parameter.k || '', c: e.parameter.course || '', n: e.parameter.who || '' }) /* 2026-12-15 「c」はグーグルの予約語で開けないので course・who */.replace(/</g, '\\u003c'); return t.evaluate().setTitle('ミスをした').addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); } // 配送員さんの「ミスをした」（2026-12-15）
  if (e && e.parameter && e.parameter.page === 'kujo') return HtmlService.createHtmlOutputFromFile('kujo').setTitle('クレーム即時対応').addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // クレーム即時対応（2026-12-07）
  const admin = e && e.parameter && e.parameter.page === 'admin';
  return HtmlService.createHtmlOutputFromFile(admin ? 'admin' : 'index')
    .setTitle(admin ? '花梨 営業手帳（管理）' : '花梨 営業手帳')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** スプレッドシートを開いたときのメニュー */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('申請書')
    .addItem('選んだ行の申請書（Excel）を作る', 'menuMakeForm')
    .addItem('選んだ行を特別食システムに登録する', 'menuRegisterSpecial')
    .addToUi();
}

// ===================== 送信 =====================
function submit(data, photoDataUrl) {
  data = Object.assign({}, data);
  const me = staff_(data['合言葉']);
  if (!me) throw new Error('合言葉が違います');
  delete data['合言葉'];
  // 決まった種類以外の弁当は「規定外の弁当」として記録し、営業責任者の承認を求める
  {
    const sel = String(data['弁当種類'] || '').split('・').filter(Boolean);
    const other = String(data['弁当種類_その他'] || '').trim() || '（内容未記入）';
    const need = [];
    if (sel.indexOf('HOT&COOL（承認が必要）') >= 0) need.push('HOT&COOL');
    if (sel.indexOf('その他（上長の承認が必要）') >= 0) need.push(other);
    data['弁当種類'] = sel.map(x => x === 'その他（上長の承認が必要）' ? other : x.replace('（承認が必要）', '')).join('・');
    if (need.length) data['規定外の弁当'] = need.join('・');
  }
  // 納品曜日の備考や「何時頃までに納品」があるときは、エリア長の承認が必要な「配送条件」として記録する
  {
    const cond = [];
    if (String(data['備考'] || '').trim()) cond.push('備考「' + String(data['備考']).trim() + '」');
    if (data['昼食_納品時刻']) cond.push('昼食 ' + data['昼食_納品時刻'] + '頃までに納品');
    if (data['夕食_納品時刻']) cond.push('夕食 ' + data['夕食_納品時刻'] + '頃までに納品');
    if (cond.length) data['配送条件'] = cond.join('／');
  }
  data['申請者'] = me.name;
  if (!data['エリア']) data['エリア'] = areaOfCourse(data['昼食_納品コース']);

  // 2026-12-21 勝江さんの決定：申請者が営業責任者本人なら、営業責任者確認は済んだ扱いにしてエリア長承認へ進める
  const selfOk = hasRole_(me, '営業責任者');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let no, rowIndex;
  try {
    const sh = sheet_();
    let head = header_(sh, Object.keys(data).concat(['停車位置写真URL'], selfOk ? ['規定外の弁当承認'] : []));
    no = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMdd') + '-' + ('00' + sh.getLastRow()).slice(-3);

    let photoUrl = '';
    if (photoDataUrl) {
      const bytes = Utilities.base64Decode(photoDataUrl.split(',')[1]);
      const blob = Utilities.newBlob(bytes, 'image/jpeg', no + '_' + (data['得意先名'] || '') + '_停車位置.jpg');
      photoUrl = outFolder_().createFile(blob).getUrl();
    }
    const rec = Object.assign({}, data, {
      '受付番号': no,
      '受付日時': Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'),
      '登録状況': selfOk ? 'エリア長承認待ち' : FIRST_STATUS,
      '停車位置写真URL': photoUrl,
    });
    if (selfOk) {
      rec['営業責任者確認'] = me.name + '（本人の申請） ' + now_();
      if (data['規定外の弁当']) rec['規定外の弁当承認'] = me.name + '（本人の申請） ' + now_();
    }
    // 電話・郵便番号の頭の0が消えないよう文字列として入れる
    sh.appendRow(head.map(h => (rec[h] === undefined || rec[h] === '' ? '' : "'" + String(rec[h]))));
    rowIndex = sh.getLastRow();
  } finally {
    lock.releaseLock();
  }

  // 申請書（Excel）を作っておく（管理者が承認前に見られるように）
  try { makeFormForRow_(rowIndex); } catch (e) {}
  // 営業責任者へ知らせる
  if (selfOk) {
    try {
      const cond = data['配送条件'];
      mailRoleShinsei_(data, 'エリア長', '【エリア長承認待ち】' + (cond ? '【配送条件あり・承認が必要】' : '') + '新規取引申請 ' + (data['得意先名'] || ''),
        '受付番号 ' + no + '\n得意先名 ' + data['得意先名'] + '\nエリア ' + (data['エリア'] || '-') + '\n申請者 ' + me.name + '（営業責任者本人の申請のため、責任者確認は済み）' +
        '\n取引開始日 ' + data['取引開始日'] + '\n特別食 ' + (data['特別食'] || '無') + (cond ? '\n配送条件：' + cond : ''), data['エリア']);
    } catch (e) {}
  } else try {
    mailRoleShinsei_(data, '営業責任者', '【営業責任者確認待ち】' + (data['規定外の弁当'] ? '【規定外の弁当あり・承認が必要】' : '') + '新規取引申請 ' + (data['得意先名'] || ''),
      '受付番号 ' + no + '\n得意先名 ' + data['得意先名'] + '\n申請者 ' + me.name +
      '\n取引開始日 ' + data['取引開始日'] + '\n特別食 ' + (data['特別食'] || '無'));
  } catch (e) {}
  // 社長へ報告（申請が来たとき）
  try { mailRoleShinsei_(data, '社長', '【社長へ報告】新規取引の申請 ' + (data['得意先名'] || ''), '受付番号 ' + no + '\n得意先名 ' + data['得意先名'] + '\nエリア ' + (data['エリア'] || '-') + '\n申請者 ' + me.name + '\n取引開始日 ' + (data['取引開始日'] || '') + '\n特別食 ' + (data['特別食'] || '無')); } catch (e) {}
  // 営業先リストから選んだ会社なら、状態を「申請中」にする
  if (data['営業先ID']) eigyoMark_(data['営業先ID'], '申請中', no);
  else eigyoMarkByName_(me.name, data['得意先名'], no); // 2026-12-21 候補から選ばずに手で打ったときも、自分の営業先に同じ会社が1つだけなら「申請中」にする
  return { no: no };
}

// ===================== 担当者・合言葉 =====================
function staffList_() {
  const ss = ss_();
  let sh = ss.getSheetByName(STAFF_SHEET);
  if (!sh) {
    sh = ss.insertSheet(STAFF_SHEET);
    sh.getRange(1, 1, 1, 7).setValues([['名前', '合言葉', '役割（営業・ドライバー・営業責任者・エリア長・事務所・報告）', 'エリア（エリア長のみ）', 'メール', '有効', 'LINE ID']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const v = sh.getDataRange().getDisplayValues();
  return v.slice(1).map((r, i) => ({ row: i + 2, name: r[0], code: String(r[1]).trim(), role: r[2], area: r[3], mail: r[4], off: ['無効', '申請中', '却下'].indexOf(String(r[5]).trim()) >= 0, line: r[6] || '' }))
    .filter(s => s.name && s.code && !s.off);
}
function staff_(code) {
  code = String(code || '').trim();
  if (code.indexOf('tsu_') === 0) return passWho_(code); // 2026-12-18 通行証（手帳に最初に入った人のまま、中のボタンを進む）
  return code ? staffList_().find(s => s.code === code) || null : null;
}
/** 入力画面用：合言葉 → 名前 */
function whoAmI(code) { const s = staff_(code); return s ? s.name : ''; }

// ===================== 承認の流れ =====================
// 営業・ドライバーが入力 → 営業責任者が確認 → そのエリアのエリア長が承認 → 事務所が確認 → デリステーション登録
// 「報告」の役割の人（配送部長）には、エリア長承認と登録完了を知らせるだけ
const FLOW = {
  '営業責任者確認待ち': { role: '営業責任者', next: 'エリア長承認待ち', col: '営業責任者確認', btn: 'エリア長へ回す' },
  'エリア長承認待ち':   { role: 'エリア長', next: '事務所確認待ち', col: 'エリア長承認', btn: '承認する' },
  '事務所確認待ち':     { role: '事務所', next: 'デリ登録待ち', col: '事務所確認', btn: '確認OK・デリステーション登録へ' },
  'デリ登録待ち':       { role: '事務所', next: '登録済', col: 'デリ登録', btn: 'デリステーションに入力済みにする' },
};
const FIRST_STATUS = '営業責任者確認待ち';
function now_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'); }
function hasRole_(s, role) { return String(s.role || '').split(/[・,、\s]+/).indexOf(role) >= 0; }
function roleHolders_(role, area) {
  return staffList_().filter(s => hasRole_(s, role) && (role !== 'エリア長' || !area || areaOk_(s, area)));
}
function areaOk_(s, area) { return !area || String(s.area || '').split(/[・,、\s]+/).indexOf(area) >= 0; }
/** この人がこの申請の今の段階を進められるか */
function canAct_(s, rec) {
  const f = FLOW[rec['登録状況']];
  if (!f || !hasRole_(s, f.role)) return false;
  if (f.role === 'エリア長') {
    const area = rec['エリア'] || '';
    const holders = roleHolders_('エリア長', area);
    return areaOk_(s, area) || !holders.length; // そのエリアのエリア長がいないときは誰でも
  }
  return true;
}
/** 配送コース → エリア（特別食システムの対応表） */
function areaOfCourse(course) {
  try {
    const c = normCourse_(course);
    if (!c) return '';
    const ms = SpreadsheetApp.openById(prop_('SPECIAL_ID')).getSheetByName('得意先マスタ');
    const v = ms.getDataRange().getValues(), h = v[0];
    const cc = h.indexOf('配送コース'), co = h.indexOf('営業所'), cnt = {};
    v.slice(1).forEach(r => { if (r[cc] === c && r[co]) cnt[r[co]] = (cnt[r[co]] || 0) + 1; });
    return Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0] || '';
  } catch (e) { return ''; }
}
/** 一人に知らせる：LINE IDがあればLINE、なければメール */
function notify_(s, subject, body) {
  const text = subject + '\n' + body + '\n\n確認画面：' + (prop_('PAGES_ON') ? PAGES_URL + 'admin.html?' + (s.code ? 'k=' + encodeURIComponent(s.code) + '&' : '') + 'openExternalBrowser=1' : APP_URL + '?page=admin' + (s.code ? '&k=' + encodeURIComponent(s.code) : ''));
  // テスト中（スクリプトプロパティ TEST_TO にLINE IDがある間）は、すべての知らせをその人だけに送る
  const testTo = prop_('TEST_TO');
  if (testTo) {
    if (prop_('LINE_TOKEN')) { try { linePush_(testTo, '【テスト・本来は ' + s.name + ' さん宛】\n' + text); } catch (e) {} }
    return;
  }
  if (s.line && prop_('LINE_TOKEN')) {
    try { linePush_(s.line, text); return; } catch (e) {}
  }
  if (s.mail) MailApp.sendEmail(s.mail, subject, text);
}
function mailRole_(role, subject, body, area) {
  let to = roleHolders_(role, area);
  if (!to.length && area) to = roleHolders_(role); // そのエリアの人がいなければ全員へ
  to.forEach(s => { try { notify_(s, subject, body); } catch (e) {} });
}
// ===================== 運用前のスイッチ（2026-12-20 勝江さんの指示） =====================
// 運用開始前は、新規取引申請を実在の人へ流さない。
//  ・テスト以外の申請は、確認・承認・差し戻しを押しても先に進まない
//  ・申請の知らせは、本来の宛先を書いたうえで「報告」の人（勝江さん）にだけ届く
// スイッチは スクリプトプロパティ UNYOU_KAISHI。「済」になるまでは運用前（何も入っていなければ運用前＝安全側）
// 運用開始の日に、勝江さんの決定のあとで unyouKaishi を実行する。戻すときは unyouMae
const PRE_LAUNCH_MSG = '運用開始前なので、この申請は先に進めません（テストの申請だけ進められます）。運用開始は勝江さんが決めます。';
function preLaunch_() { return prop_('UNYOU_KAISHI') !== '済'; }
function isTestRec_(rec) { return /【テスト】/.test(String(rec['申請者'] || '') + String(rec['得意先名'] || '')); }
function unyouKaishi() { PropertiesService.getScriptProperties().setProperty('UNYOU_KAISHI', '済'); Logger.log('運用開始にしました：申請が実在の人へ流れます'); }
function unyouMae() { PropertiesService.getScriptProperties().deleteProperty('UNYOU_KAISHI'); Logger.log('運用前にしました：申請は実在の人へ流れません'); }
/** 申請の知らせ：運用前は本来の宛先を書いて「報告」の人だけに送る。運用後は mailRole_ と同じ */
function mailRoleShinsei_(rec, role, subject, body, area) {
  let to = roleHolders_(role, area);
  if (!to.length && area) to = roleHolders_(role);
  if (!preLaunch_()) { to.forEach(s => { try { notify_(s, subject, body); } catch (e) {} shinseiPush_(s, subject, body); }); return; }
  const names = to.map(s => s.name).join('・') || role;
  const sub2 = '【運用前・本来は ' + names + ' さん宛（その人には送っていません）】' + subject;
  roleHolders_('報告').forEach(k => { try { notify_(k, sub2, body); } catch (e) {} shinseiPush_(k, sub2, body); });
}
/** 2026-12-21 勝江さんの決定「手帳も鳴らす（LINEと両方）」：申請の知らせで、その人の営業手帳・配送手帳（名前「配送:○○」）も鳴らす */
function shinseiPush_(s, subject, body) {
  const url = PAGES_URL + 'admin.html?' + (s.code ? 'k=' + encodeURIComponent(s.code) + '&' : '') + 'openExternalBrowser=1';
  [s.name, '配送:' + s.name].forEach(n => { try { pushTo_(n, subject, String(body || ''), url); } catch (e) {} });
}
/** 確かめるだけ（何も書きかえない・知らせない）：スイッチの状態と、申請ごとに進められるかをログに出す */
function unyouMaeCheck() {
  const sh = sheet_(), v = sh.getDataRange().getDisplayValues(), h = v[0];
  Logger.log('運用前？ ' + preLaunch_());
  v.slice(1).forEach((r, i) => {
    const rec = {}; h.forEach((k, j) => rec[k] = r[j]);
    if (!FLOW[rec['登録状況']]) return;
    Logger.log(rec['受付番号'] + ' ' + rec['得意先名'] + '（' + rec['登録状況'] + '）→ ' + (preLaunch_() && !isTestRec_(rec) ? '止める' : '進められる'));
  });
}
function linePush_(to, text) {
  const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + prop_('LINE_TOKEN') },
    payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: text.slice(0, 4900) }] })
  });
  if (r.getResponseCode() !== 200) throw new Error('LINE送信失敗 ' + r.getContentText());
}
function lineReply_(token, text) {
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + prop_('LINE_TOKEN') },
    payload: JSON.stringify({ replyToken: token, messages: [{ type: 'text', text: text }] })
  });
}
/** LINEからの受信（Webhook）：合言葉が送られてきたら、その人のLINE IDを担当者シートに登録 */
// 画面（GitHub Pages に置いた index.html / admin.html）から呼ばれる操作。ここに書いたものだけ使える
const API_FNS = ['registerStaff', 'staffStatus', 'adminStaffRequests', 'adminStaffDecide', 'submit', 'checkArea', 'checkAreaByAddress', 'saveStops', 'whoAmI', 'checkSpecialName', 'areaOfCourse', 'mapSearch', 'zip', 'getCourses', 'adminList', 'adminApprove', 'adminReject', 'adminPdf', 'eigyoOcr', 'eigyoList', 'eigyoGet', 'eigyoDupCheck', 'eigyoSave', 'eigyoSuggest', 'eigyoClassify', 'eigyoCardImage', 'eigyoCards', 'eigyoNippo', 'jimuMieru', 'eigyoCardGet', 'eigyoCardRotate', 'mapNearby', 'mapPlace', 'sendKatsueReport', 'gpsPut', 'gpsHello', 'gpsMap', 'eigyoMapData', 'annaiInit', 'annaiList', 'annaiCust', 'annaiSave', 'annaiMine', 'annaiProg', 'annaiApply', 'eigyoReport', 'eigyoReportSheet', 'msnSave', 'msnEnd', 'msnProg', 'msnPreview', 'clmList', 'bentoDay', 'bentoPut', 'bentoToday', 'pushSub', 'pushTest', 'pushNext', 'pushSubHaisou', 'pushTestHaisou'];
function doPost(e) {
  let req = null;
  try { req = JSON.parse(e.postData.contents); } catch (x) {}
  if (req && req.api) {
    let out;
    try {
      if (API_FNS.indexOf(req.api) < 0) throw new Error('使えない操作です');
      out = { ok: true, result: globalThis[req.api].apply(null, req.args || []) };
    } catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }
  try {
    const body = JSON.parse(e.postData.contents);
    (body.events || []).forEach(ev => {
      if (ev.type === 'follow') {
        lineReply_(ev.replyToken, '友だち追加ありがとうございます。\n新規取引申請のお知らせを受け取るには、自分の合言葉をこのトークに送ってください。');
      } else if (ev.type === 'message' && ev.message.type === 'text' && ev.source && ev.source.userId) {
        const s = staff_(ev.message.text);
        if (s) {
          ss_().getSheetByName(STAFF_SHEET).getRange(s.row, 7).setValue(ev.source.userId);
          lineReply_(ev.replyToken, s.name + ' さんを登録しました（' + s.role + '）。\nこれから新規取引申請のお知らせがここに届きます。');
        } else {
          lineReply_(ev.replyToken, '合言葉が見つかりませんでした。もう一度送ってください。');
        }
      }
    });
  } catch (err) {}
  return ContentService.createTextOutput('OK');
}
function staffByCode_(code) {
  const s = staff_(code);
  if (!s) throw new Error('合言葉が違います');
  return s;
}

/** 確認画面：自分の番の申請と、最近の処理 */
function adminList(code) {
  const me = staffByCode_(code);
  const sh = sheet_();

  const out = { me: me.name, roles: String(me.role), flow: FLOW, rows: [] };
  if (sh.getLastRow() < 2) return out;
  const v = sh.getDataRange().getDisplayValues(), h = v[0];
  const rows = v.slice(1).map(r => { const o = {}; h.forEach((k, i) => { if (r[i] !== '') o[k] = String(r[i]).replace(/^'/, ''); }); return o; });
  const mine = rows.filter(r => canAct_(me, r)).map(r => Object.assign(r, { _mine: 1 }));
  const mySub = rows.filter(r => r['申請者'] === me.name && !r._mine);
  // 報告の役割の人は全件を見られる
  const recent = rows.filter(r => mine.indexOf(r) < 0 && mySub.indexOf(r) < 0).slice(hasRole_(me, '報告') || hasRole_(me, '社長') ? -50 : -10);
  out.rows = mine.concat(mySub.slice(-10).reverse(), recent.reverse());
  return out;
}
function findRow_(sh, no) {
  const v = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]).replace(/^'/, '') === no) return i + 1;
  throw new Error('受付番号 ' + no + ' が見つかりません');
}
/** 次へ進める。事務所は得意先CDなどもここで入れられる */
function adminApprove(code, no, extra) {
  const me = staffByCode_(code);
  const sh = sheet_(), row = findRow_(sh, no);
  const rec = rowRecord_(sh, row);
  const st = rec['登録状況'], f = FLOW[st];
  if (!f) throw new Error('この申請はすでに「' + st + '」です');
  if (!canAct_(me, rec)) throw new Error('この段階は「' + f.role + (f.role === 'エリア長' && rec['エリア'] ? '（' + rec['エリア'] + '）' : '') + '」の担当です');
  // 2026-12-20 勝江さんの指示：運用開始前は、テスト以外の申請を先に進めない（実在の人へ流さないため）
  if (preLaunch_() && !isTestRec_(rec)) throw new Error(PRE_LAUNCH_MSG);
  const msg = [];
  if (extra) Object.keys(extra).forEach(k => {
    if (['得意先CD', 'ドライバー引継日', 'ドライバー配送開始日', 'ドライバー回収開始日', '事務所メモ'].indexOf(k) >= 0 && extra[k] !== undefined)
      setCell_(sh, row, k, "'" + extra[k]);
  });
  setCell_(sh, row, f.col, me.name + ' ' + now_());
  if (st === '営業責任者確認待ち' && rec['規定外の弁当']) setCell_(sh, row, '規定外の弁当承認', me.name + ' ' + now_());
  if (st === 'エリア長承認待ち' && rec['配送条件']) setCell_(sh, row, '配送条件承認', me.name + ' ' + now_());
  if (st === 'エリア長承認待ち' && rec['特別食'] === '有') {
    try { msg.push(registerSpecialForRow_(row)); } catch (e) { msg.push('特別食システム登録に失敗：' + e.message); }
  }
  if (f.next === '登録済') { setCell_(sh, row, '登録日時', now_()); eigyoMark_(rec['営業先ID'], '契約済み', no); }
  setCell_(sh, row, '登録状況', f.next);
  // 申請書に出る中身（入力内容と得意先CD）が変わるときだけ作り直す（承認のたびに作らない＝速くする）
  if (st === '事務所確認待ち' || !rec['申請書']) {
    try { makeFormForRow_(row); } catch (e) { msg.push('申請書の作成に失敗：' + e.message); }
  }
  const nf = FLOW[f.next];
  const info = '受付番号 ' + no + '\n得意先名 ' + rec['得意先名'] + '\nエリア ' + (rec['エリア'] || '-') + '\n申請者 ' + rec['申請者'] + '\n' + f.col + '：' + me.name;
  const condTag = nf && nf.role === 'エリア長' && rec['配送条件'];
  if (nf && nf.role !== f.role) mailRoleShinsei_(rec, nf.role, '【' + f.next + '】' + (condTag ? '【配送条件あり・承認が必要】' : '') + '新規取引申請 ' + rec['得意先名'], info + (condTag ? '\n配送条件：' + rec['配送条件'] : ''), rec['エリア']);
  // 配送部長などへの報告（エリア長承認・登録完了のとき）
  if (st === 'エリア長承認待ち' || f.next === '登録済') {
    mailRoleShinsei_(rec, '報告', '【報告】' + (f.next === '登録済' ? '登録完了' : 'エリア長承認') + ' ' + rec['得意先名'], info + (msg.length ? '\n' + msg.join('\n') : ''));
  }
  // 登録完了の報告：社長・営業責任者・そのエリアのエリア長へ（配送部長へは上の【報告】で届く）（2026-11-16 勝江さん指示）
  if (f.next === '登録済') {
    const doneSub = '【登録完了】' + rec['得意先名'];
    const doneBody = info + (rec['得意先CD'] ? '\n得意先CD ' + rec['得意先CD'] : '') + '\nデリステーションへの登録が済みました。';
    try { mailRoleShinsei_(rec, '社長', doneSub, doneBody); } catch (e) {}
    try { mailRoleShinsei_(rec, '営業責任者', doneSub, doneBody); } catch (e) {}
    try { mailRoleShinsei_(rec, 'エリア長', doneSub, doneBody, rec['エリア']); } catch (e) {}
  } else {
    // ここまでに承認した人（営業責任者から上）に「いまどこまで進んだか」を知らせる
    if (!preLaunch_()) { try { notifyProgress_(rec, me, f.next); } catch (e) {} } // 運用前は進み具合の知らせを出さない
  }
  return ['「' + f.next + '」にしました。'].concat(msg).join('\n');
}
/** 進み具合の知らせ：前の段階の承認者（営業責任者・エリア長・事務所）へ */
function notifyProgress_(rec, me, newSt) {
  const names = [];
  const add = n => {
    n = String(n || '').replace(/\s+\d{4}\/\d{1,2}\/\d{1,2}.*$/, '').trim();
    if (n && n !== me.name && names.indexOf(n) < 0) names.push(n);
  };
  // 申請者には送らない（差し戻しのときだけ送る）。営業責任者から上の、ここまでに確認した人だけに送る
  ['営業責任者確認', 'エリア長承認', '事務所確認'].forEach(k => add(rec[k]));
  if (!names.length) return;
  const all = staffList_();
  const subject = '【進み具合】' + rec['得意先名'] + '：いまは「' + newSt + '」';
  const body = '受付番号 ' + rec['受付番号'] + '\n' + me.name + ' さんが確認しました。\n' + (newSt === '登録済' ? 'デリステーションへの登録が済みました。' : '次は「' + newSt + '」です。');
  names.forEach(n => { const p = all.filter(x => x.name === n)[0]; if (p) { try { notify_(p, subject, body); } catch (e) {} } });
}
function adminReject(code, no, reason) {
  const me = staffByCode_(code);
  const sh = sheet_(), row = findRow_(sh, no);
  const rec = rowRecord_(sh, row), f = FLOW[rec['登録状況']];
  if (!f || !canAct_(me, rec)) throw new Error('この申請を差し戻す担当ではありません');
  if (preLaunch_() && !isTestRec_(rec)) throw new Error(PRE_LAUNCH_MSG); // 2026-12-20 運用前は差し戻しも止める
  setCell_(sh, row, '登録状況', '差し戻し');
  setCell_(sh, row, '差し戻し理由', me.name + '（' + f.role + '）：' + (reason || '') + ' ' + now_());
  const ap = staffList_().find(s => s.name === rec['申請者']);
  // 2026-12-11 勝江さんの指示：差し戻しはアプリの中で知らせる。申請した人のスマホを鳴らし、営業手帳を開くと赤い画面で出す（myRejects）。
  // スマホがまだ登録されていない人にだけ、これまでどおりラインかメールで送る
  if (ap) {
    let n = 0;
    try { n = pushTo_(ap.name, '【差し戻し】' + rec['得意先名'], '理由：' + (reason || '') + '\n差し戻した人：' + me.name + '\n営業手帳を開いて、直して出し直してください', PAGES_URL + 'index.html'); } catch (e) {}
    if (!n) { try { notify_(ap, '【差し戻し】新規取引申請 ' + rec['得意先名'], '理由：' + reason + '\n差し戻した人：' + me.name); } catch (e) {} }
  }
  return '差し戻しました';
}

// ===================== 申請書（Excel） =====================
function menuMakeForm() {
  const r = SpreadsheetApp.getActiveSheet().getActiveRange().getRow();
  if (r < 2) return SpreadsheetApp.getUi().alert('申請の行を選んでください');
  const url = makeFormForRow_(r);
  SpreadsheetApp.getUi().alert('申請書を作りました。\n' + url);
}

/** 指定行の申請から、元のExcel雛形に書き込んだ申請書を作る（同じ受付番号の古いファイルは置き換え） */
function makeFormForRow_(row) {
  const sh = sheet_();
  const rec = rowRecord_(sh, row);
  const tpl = DriveApp.getFileById(prop_('TEMPLATE_ID')).getBlob();
  const parts = Utilities.unzip(tpl.setContentType('application/zip'));
  const files = {};
  parts.forEach(b => {
    const n = b.getName();
    if (n === 'xl/workbook.xml' || n === 'xl/styles.xml' || n === 'xl/_rels/workbook.xml.rels' || /^xl\/worksheets\/sheet\d+\.xml$/.test(n)) {
      files[n] = b.getDataAsString('UTF-8');
    }
  });
  fillXlsxParts(files, buildCells(rec));
  const out = parts.map(b => files[b.getName()] !== undefined
    ? Utilities.newBlob(files[b.getName()], 'application/xml', b.getName()) : b);
  const name = '新規取引申請書_' + rec['受付番号'] + '_' + (rec['得意先名'] || '') + '.xlsx';
  const zip = Utilities.zip(out, name).setContentType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');

  const folder = outFolder_();
  const old = folder.getFilesByName(name);
  while (old.hasNext()) old.next().setTrashed(true);
  const url = folder.createFile(zip).getUrl();
  setCell_(sh, row, '申請書', url);
  return url;
}

// ===================== 特別食システム登録 =====================
function menuRegisterSpecial() {
  const r = SpreadsheetApp.getActiveSheet().getActiveRange().getRow();
  if (r < 2) return SpreadsheetApp.getUi().alert('申請の行を選んでください');
  SpreadsheetApp.getUi().alert(registerSpecialForRow_(r));
}

function registerSpecialForRow_(row) {
  const sh = sheet_();
  const rec = rowRecord_(sh, row);
  // テスト中は特別食システムのテスト用コピーに登録する
  const ss = SpreadsheetApp.openById(prop_('TEST_SPECIAL_ID') || prop_('SPECIAL_ID'));
  const ms = ss.getSheetByName('得意先マスタ');
  const mv = ms.getDataRange().getValues();
  const h = mv[0];
  const col = n => h.indexOf(n);
  const name = String(rec['得意先名'] || '').trim();

  // 既存の得意先と照らし合わせる
  const pickd = String(rec['特別食システム照合'] || '');
  const pm = /^既存:(\d+)/.exec(pickd);
  if (pm) {
    setCell_(sh, row, '特別食システム', '既存の得意先 ' + pm[1] + '（新規登録なし）');
    return name + ' は既存の得意先（コード ' + pm[1] + '）として扱いました';
  }
  const sims = similarSpecial_(mv, h, name);
  if (sims.length && sims[0].score >= 0.999 && pickd !== '新規') {
    setCell_(sh, row, '特別食システム', '要確認：同名あり ' + sims[0].code + ' ' + sims[0].name);
    return name + ' と同じ名前がすでにあります（コード ' + sims[0].code + '）。登録していません';
  }
  const code = Math.max.apply(null, mv.slice(1).map(r => Number(r[col('得意先コード')]) || 0)) + 1;

  // 配送コース → 営業所（マスタで一番多い組み合わせ）
  const course = normCourse_(rec['昼食_納品コース']);
  const cnt = {};
  mv.slice(1).forEach(r => { if (r[col('配送コース')] === course) cnt[r[col('営業所')]] = (cnt[r[col('営業所')]] || 0) + 1; });
  const office = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0] || '';

  const menus = String(rec['特別食メニュー'] || '').split('・').filter(Boolean);
  if (rec['カレー'] === '有' && menus.indexOf('カレー') < 0) menus.push('カレー');
  if (rec['中華丼'] === '有' && menus.indexOf('中華丼') < 0) menus.push('中華丼');
  const days = String(rec['特別食_希望曜日'] || '').split('・').filter(Boolean);
  const ng = String(rec['特別食_NG曜日'] || '').split('・').filter(Boolean);
  const weeks = String(rec['特別食_指定週'] || '').split('・').filter(Boolean);
  const shime = rec['締日'] ? (String(rec['締日']) === '31' ? '末日' : rec['締日'] + '日') : '末日';
  const food = rec['特別食_基本食数'] || rec['カレー_食数'] || rec['中華丼_食数'] || rec['基本個数'] || '';

  const r = new Array(h.length).fill('');
  const set = (n, v) => { if (col(n) >= 0) r[col(n)] = v; };
  set('状態', SPECIAL_NEW_STATUS);
  set('得意先コード', code);
  set('得意先名', name);
  set('表示名 (短縮)', name);
  set('フリガナ', rec['フリガナ'] || '');
  set('契約コース', rec['特別食_契約コース'] || '');
  set('基本食数', food === '' ? '' : Number(food));
  ['カレー', '中華丼', '温うどん', '冷うどん', '温そば', '冷そば', 'レトルト', 'かきたま汁', '豚汁', 'コンソメスープ']
    .forEach(m => { if (menus.indexOf(m) >= 0) set(m, '○'); });
  set('案内状枚数', 1);
  set('交代の有無', 'なし');
  set('締め日', shime);
  set('営業所', office);
  set('配送コース', course);
  weeks.forEach(w => set(w, '○'));
  days.forEach(d => set(d, '○'));
  ng.forEach(d => set('NG' + d, '○'));
  set('備考', ['新規取引申請 ' + rec['受付番号'] + ' より登録',
    rec['特別食_実施日'] ? rec['特別食_実施日'] + 'より実施' : '',
    rec['頻度・要領'], rec['実施日程'], rec['特別食_備考'],
    rec['得意先CD'] ? 'デリステCD ' + rec['得意先CD'] : ''].filter(Boolean).join(' / '));
  ms.appendRow(r);

  // 納品容器
  const box = [rec['カレー_ルー容器'], rec['中華丼_ルー容器']].filter(Boolean)
    .filter((x, i, a) => a.indexOf(x) === i).join('・');
  const vs = ss.getSheetByName('納品容器');
  if (vs) {
    const vv = vs.getRange('A:A').getValues();
    let last = vv.length; while (last > 1 && vv[last - 1][0] === '') last--;
    vs.getRange(last + 1, 1, 1, 3).setValues([[String(code), name, box]]);
  }
  const warn = sims.length ? ' ※似た名前あり：' + sims.slice(0, 2).map(x => x.code + ' ' + x.name).join('、') : '';
  setCell_(sh, row, '特別食システム', '新規登録 ' + code + (office ? '（' + office + '）' : '（営業所 要確認）') + warn);
  return name + ' を特別食システムに登録しました（コード ' + code + '）';
}

/** 会社名の表記ゆれをそろえる */
function normName_(s) {
  return String(s || '')
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/株式会社|有限会社|合同会社|\(株\)|（株）|㈱|\(有\)|（有）|㈲/g, '')
    .replace(/[\s　・･\-－ー（）()「」]/g, '').toLowerCase();
}
/** 似ている度合い（0〜1）：文字の2文字組の重なり */
function sim_(a, b) {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.indexOf(b) >= 0 || b.indexOf(a) >= 0) return 0.9 * Math.min(a.length, b.length) / Math.max(a.length, b.length) + 0.1;
  const bg = s => { const o = {}; for (let i = 0; i < s.length - 1; i++) o[s.substr(i, 2)] = 1; return o; };
  const x = bg(a), y = bg(b); let n = 0;
  Object.keys(x).forEach(k => { if (y[k]) n++; });
  const t = Object.keys(x).length + Object.keys(y).length;
  return t ? 2 * n / t : 0;
}
function similarSpecial_(mv, h, name) {
  const nm = normName_(name), ci = h.indexOf('得意先名'), cc = h.indexOf('得意先コード'), cs = h.indexOf('状態'), cd = h.indexOf('表示名 (短縮)');
  return mv.slice(1).map(r => {
    const score = Math.max(sim_(nm, normName_(r[ci])), cd >= 0 ? sim_(nm, normName_(r[cd])) : 0);
    return { code: String(r[cc]), name: String(r[ci]), status: String(r[cs] || ''), score: score };
  }).filter(x => x.name && x.score >= 0.5).sort((a, b) => b.score - a.score).slice(0, 5);
}
/** 入力画面用：特別食システムに似た得意先があるか */
function checkSpecialName(name) {
  try {
    const ms = SpreadsheetApp.openById(prop_('SPECIAL_ID')).getSheetByName('得意先マスタ');
    const mv = ms.getDataRange().getValues();
    return similarSpecial_(mv, mv[0], name);
  } catch (e) { return []; }
}

function normCourse_(c) {
  c = String(c || '').trim();
  if (!c) return '';
  return /コース$/.test(c) ? c : c + 'コース';
}

/** 入力画面の「コース」候補（特別食システムの配送コース） */
function getCourses() {
  try {
    const ms = SpreadsheetApp.openById(prop_('SPECIAL_ID')).getSheetByName('得意先マスタ');
    const v = ms.getDataRange().getValues();
    const c = v[0].indexOf('配送コース');
    return v.slice(1).map(r => r[c]).filter((x, i, a) => x && a.indexOf(x) === i).sort();
  } catch (e) { return []; }
}

// ===================== 郵便番号 → 住所 =====================
function zip(z) {
  try {
    const j = JSON.parse(UrlFetchApp.fetch('https://zipcloud.ibsnet.co.jp/api/search?zipcode=' + encodeURIComponent(z)).getContentText());
    const r = j.results && j.results[0];
    return r ? r.address1 + r.address2 + r.address3 : '';
  } catch (e) { return ''; }
}

// ===================== 共通 =====================
function sheet_() {
  const ss = ss_();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}
function header_(sh, keys) {
  let head = sh.getLastRow() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  if (!head.length || head[0] === '') head = FIXED_HEAD.slice();
  FIXED_HEAD.concat(keys).forEach(k => { if (head.indexOf(k) < 0) head.push(k); });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return head;
}
function rowRecord_(sh, row) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const vals = sh.getRange(row, 1, 1, head.length).getDisplayValues()[0];
  const rec = {};
  head.forEach((h, i) => { rec[h] = vals[i]; });
  return rec;
}
function setCell_(sh, row, name, val) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  let c = head.indexOf(name) + 1;
  if (!c) { c = head.length + 1; sh.getRange(1, c).setValue(name).setFontWeight('bold'); }
  sh.getRange(row, c).setValue(val);
}
function outFolder_() {
  return DriveApp.getFolderById(prop_('OUT_FOLDER_ID'));
}

/** PC側（デリステーション登録）用：未登録の行をCSVで返す */
function exportPendingCsv() {
  const v = sheet_().getDataRange().getDisplayValues();
  const head = v[0], st = head.indexOf('登録状況');
  const rows = [head].concat(v.slice(1).filter(r => r[st] === 'デリ登録待ち'));
  return rows.map(r => r.map(c => '"' + String(c).replace(/"/g, '""') + '"').join(',')).join('\r\n');
}

// ===================== 地図で探す（GAS標準のGoogleマップ機能。キー・登録不要） =====================
function mapSearch(q) {
  q = String(q || '').trim();
  if (!q) return [];
  const geo = Maps.newGeocoder().setLanguage('ja').setRegion('jp')
    // 兵庫県あたりを優先
    .setBounds(34.15, 134.25, 35.70, 135.47);
  let res = geo.geocode(q);
  if ((!res.results || !res.results.length) && !/兵庫|大阪|岡山|京都/.test(q)) res = geo.geocode(q + ' 兵庫県');
  return (res.results || []).slice(0, 5).map(r => {
    const comp = t => { const c = r.address_components.find(a => a.types.indexOf(t) >= 0); return c ? c.long_name : ''; };
    const name = comp('establishment') || comp('point_of_interest') || '';
    const zip = comp('postal_code');
    const address = String(r.formatted_address || '').replace(/^日本、\s*/, '').replace(/^〒\d{3}-\d{4}\s*/, '');
    const lat = r.geometry.location.lat, lng = r.geometry.location.lng;
    let img = '';
    try {
      const blob = Maps.newStaticMap().setSize(640, 320).setLanguage('ja').setZoom(17)
        .setCenter(lat, lng).addMarker(lat, lng).getBlob();
      img = 'data:image/png;base64,' + Utilities.base64Encode(blob.getBytes());
    } catch (e) {}
    return {
      name: name, address: address, zip: zip, lat: lat, lng: lng,
      url: 'https://www.google.com/maps/search/?api=1&query=' + lat + ',' + lng +
        (r.place_id ? '&query_place_id=' + r.place_id : ''),
      img: img
    };
  });
}

/**
 * 申請データ（1件）→ 元のExcel雛形の各セルに入れる文字 を作る
 * buildCells(rec) は { '表': {セル: 値}, '裏ｖ2': {...} } を返す（GASでもNodeでも動く純粋関数）
 * 選んだ選択肢は【】で囲んで印刷時に分かるようにする
 */
function buildCells(rec) {
  const v = k => (rec[k] === undefined || rec[k] === null) ? '' : String(rec[k]).trim();
  const has = (k, o) => v(k).split('・').indexOf(o) >= 0 || v(k) === o;
  const pick = (k, opts, sep) => opts.map(o => has(k, o) ? '【' + o + '】' : o).join(sep || ' ・ ');
  const pickVal = (val, opts, sep) => opts.map(o => val === o ? '【' + o + '】' : o).join(sep || ' ・ ');
  const pad = (s, n) => { s = String(s); while (s.length < n) s = '　' + s; return s; };
  const ymd = d => { const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(d || ''); return m ? [+m[1], +m[2], +m[3]] : null; };
  const reiwa = (d, tail) => { const a = ymd(d); return a ? '令和 ' + (a[0] - 2018) + ' 年 ' + a[1] + ' 月 ' + a[2] + ' 日' + tail : '令和　  　年　  　月　  　日' + tail; };
  const md = d => { const a = ymd(d); return a ? a[0] + '/' + a[1] + '/' + a[2] : ''; };
  const hm = t => { const m = /^(\d{1,2}):(\d{2})/.exec(t || ''); return m ? [+m[1], m[2]] : ['　', '　'];};
  const zipAddr = (z, a) => '〒' + (z || '    -') + '　' + (a || '');
  const yen = k => v(k) ? Number(v(k)).toLocaleString('ja-JP') + '円' : '　　　　　　円';
  const tax = '（' + pickVal(v('税区分') === '税別' ? '別' : (v('税区分') ? '込' : ''), ['込', '別'], '・') + '）';
  // 毎日配送/まとめ置き/無 の3択
  const dist = k => {
    const x = v(k);
    const a = x === '有（毎日配送）', b = x === '有（まとめ置き）', n = x === '無';
    return '    ' + ((a || b) ? '【有】' : '有') + '　 （ ' + (a ? '【毎日配送】' : '毎日配送') + '   ・ ' + (b ? '【まとめ置き】' : 'まとめ置き') + ' ）　・ ' + (n ? '【無】' : '無') + '　　＊推奨毎日配送';
  };
  const S = {}, B = {};
  const crs = k => v(k).replace(/コース$/, '');

  // ---- 右上（事務所記入欄）----
  S.P1 = md(v('ドライバー引継日'));
  S.P2 = md(v('ドライバー配送開始日'));
  S.P3 = md(v('ドライバー回収開始日'));
  S.I3 = '得意先CD：' + v('得意先CD');
  { const a = ymd(v('申請日')); S.A3 = a ? '申請日：令和 ' + (a[0] - 2018) + '年 ' + a[1] + '月 ' + a[2] + '日' : '申請日：令和　 年　 月　 日'; }

  // ---- 基本 ----
  S.D5 = v('得意先名');
  S.K5 = v('前取引メーカー');
  S.D6 = v('得意先担当者');
  S.K6 = v('役職');
  S.D7 = zipAddr(v('納品先郵便番号'), v('納品先住所'));
  const sameBill = v('請求先は納品先と同じ') !== '別';
  S.D8 = sameBill ? '納品先と同じ' : zipAddr(v('請求先郵便番号'), v('請求先住所'));
  S.K8 = pick('請求書の渡し方', ['郵送', '手渡し']);
  S.D9 = '　' + pickVal(v('手渡し方法'), ['弁当と一緒に置く', '直接手渡し'], '   ・   ') + ' 場所(　' + v('手渡し場所') + '　)';
  S.D10 = v('TEL');
  S.J10 = v('FAX');
  S.D11 = reiwa(v('取引開始日'), '開始');
  S.J11 = reiwa(v('現場の場合_終了予定日'), '頃迄');
  S.D12 = pick('月交代', ['有', '無']);
  S.D13 = v('受注方法');
  S.D14 = v('弁当種類');
  S.J14 = v('基本個数') ? v('基本個数') + ' 個' : '';
  ['D', 'F', 'H', 'J', 'L'].forEach((c, i) => {
    S[c + '16'] = tax;
    S[c + '17'] = yen(['単価_セット', '単価_おかずのみ', '単価_ライスのみ', '単価_大ライス', '単価_大ライスセット'][i]);
  });
  S.E18 = v('締日') ? (v('締日') === '31' ? '末日' : v('締日') + ' 日') : '　　　　　日';
  S.H18 = v('振込日_月') === '翌々月' ? '【翌々月】' : pickVal(v('振込日_月'), ['当月', '翌月'], '\n');
  S.I18 = (v('振込日_日') || '　') + '日';
  S.K18 = v('集金日_月') === '翌々月' ? '【翌々月】' : pickVal(v('集金日_月'), ['当月', '翌月'], '\n');
  S.L18 = (v('集金日_日') || '　') + '日';
  const wd = ['月', '火', '水', '木', '金', '土', '日', '祝'];
  S.D19 = pick('昼食納品曜日', wd, '・');
  S.D20 = pick('夕食納品曜日', wd, '・');
  S.L19 = pick('大型連休', ['出', '休']);
  S.L20 = pick('カレンダー', ['有', '無']);
  S.U19 = 'ＩＨスイッチ（ ' + pickVal(v('IHスイッチ'), ['保温', 'さわらない'], ' ・ ') + ' ）';
  // 備考欄：1行ずつ下の行に書く（1つのセルに詰めると切れるため）
  {
    const memo = [v('フリガナ') && 'フリガナ：' + v('フリガナ'), v('振込手数料') && '振込手数料：' + v('振込手数料')]
      .concat(v('備考').split('\n')).map(t => String(t || '').trim()).filter(Boolean);
    if (memo.length > 9) memo.splice(8, memo.length - 8, memo.slice(8).join('　'));
    memo.forEach((t, i) => { S['N' + (20 + i)] = t; });
  }
  // 地図・停車位置（右上の大きい枠）
  S.N6 = v('車両停車位置・地図メモ') + (v('GoogleマップURL') ? '\n地図：' + v('GoogleマップURL') : '') + (v('停車位置写真URL') ? '\n写真：' + v('停車位置写真URL') : '');

  // ---- 配送 ----
  const t1 = hm(v('昼食_納品時刻')), t2 = hm(v('昼食_回収スタート時刻')), t3 = hm(v('夕食_納品時刻'));
  S.D21 = crs('昼食_納品コース'); S.G21 = v('昼食_納品_前の得意先');
  S.J21 = t1[0] + '時 ' + t1[1] + '分頃迄に納品';
  S.D22 = '前の得意先　' + (v('昼食_納品_前の得意先') || '　　　　　　　　　　') + '　からの所要時間　' + (v('昼食_前の得意先からの所要時間') || '　　') + '分';
  S.D23 = pick('昼食_回収', ['翌日納品時', '当日']);
  S.K23 = t2[0] + '時 ' + t2[1] + '分以降';
  S.D24 = crs('昼食_回収コース'); S.G24 = v('昼食_回収_前の得意先');
  S.D25 = crs('夕食_納品コース'); S.G25 = v('夕食_納品_前の得意先');
  S.J25 = t3[0] + '時 ' + t3[1] + '分頃迄に納品';

  // ---- 特別食・みそ汁・付帯品 ----
  S.D26 = pick('特別食', ['有', '無'], '　・　');
  const sz = v('寸胴サイズ');
  S.D27 = '寸胴サイズ 　' + (sz ? sz.replace(/（.*/, '') : '　　') + '　(　' + (v('寸胴個数') || '　') + '　個 ) （平日以外は　' + pickVal(v('平日以外の練りみそ'), ['練OK', '不可'], '　・　') + '　）';
  S.D28 = '目安　' + ['S（15）', 'M（15～25）', 'L（25～35）', '2L（35～50）'].map((o, i) =>
    sz === ['S（15）', 'M（15〜25）', 'L（25〜35）', '2L（35〜50）'][i] ? '【' + o + '】' : o).join('　') +
    '　' + (sz === 'Sジャー' ? '【Sｼﾞｬｰ】' : 'Sｼﾞｬｰ') + '　' + (v('Sジャー容量') || '　') + 'ℓ　' + (sz === 'Sジャー' ? v('寸胴個数') : '　') + '個';
  S.D29 = dist('練りみそ');
  S.D30 = dist('ふりかけ');
  S.D31 = dist('お箸');
  S.D32 = pick('しょうゆ', ['有', '無']);
  S.F32 = v('しょうゆ形状') === 'スティック' ? '●ｽﾃｨｯｸ・ﾎﾞﾄﾙ' : v('しょうゆ形状') === 'ボトル' ? 'ｽﾃｨｯｸ・●ﾎﾞﾄﾙ' : 'ｽﾃｨｯｸ・ﾎﾞﾄﾙ';
  S.J32 = pick('ソース', ['有', '無']);
  S.L32 = v('ソース形状') === 'スティック' ? '●ｽﾃｨｯｸ・ﾎﾞﾄﾙ' : v('ソース形状') === 'ボトル' ? 'ｽﾃｨｯｸ・●ﾎﾞﾄﾙ' : 'ｽﾃｨｯｸ・ﾎﾞﾄﾙ';
  S.D33 = pick('お茶', ['有', '無'], '・') + '（' + (v('お茶容器') === 'ジャグ' ? '●ｼﾞｬｸﾞ' : 'ｼﾞｬｸﾞ') + '・' + (v('お茶容器') === 'ポリ' ? '●ﾎﾟﾘ' : 'ﾎﾟﾘ') + '）';
  S.J33 = pick('湯呑', ['有', '無'], '　・　');
  const sw = v('汁椀');
  S.P30 = '    ' + (sw && sw !== '無' ? '【有】' : '有') + '　・　' + ['毎日配送', '先方分使用', '貸与'].map(o => sw === o ? '【' + o + '】' : o).join('　・　') +
    '　(　' + (v('汁椀貸与数') || '　') + '　個　)　・　' + (sw === '無' ? '【無】' : '無');
  S.P31 = '    ' + pick('お玉', ['有', '無'], '　・　') + ' ⇒ 有の場合（本数　' + (v('お玉配送') === '毎日配送' ? v('お玉本数') : '　') + '　本　' +
    pickVal(v('お玉配送'), ['毎日配送', '貸与'], '　・　') + '　' + (v('お玉配送') === '貸与' ? v('お玉本数') : '　') + '　本）';
  S.P32 = '    ' + pick('温蔵庫', ['有', '無'], '　・　');
  S.U32 = '型番　' + v('温蔵庫型番') + '　（ ' + (v('温蔵庫台数') || '　') + ' 台）';
  S.P33 = '　ＩＨ　' + (v('IH貸与台数') || '　') + '　台　他（ ' + v('その他貸与物');

  // ---- 裏面（特別食）----
  if (v('特別食') === '有') {
    B.D1 = v('得意先名');
    const a = ymd(v('特別食_実施日'));
    B.M1 = a ? a[1] + '月 ' + a[2] + '日より' : '月　　　日より';
    const c = ymd(v('島津さん連絡日'));
    B.Q1 = '※　島津さんへの事前連絡　（ ' + pick('島津さんへの事前連絡', ['済', '未']) + ' ）連絡日 ' + (c ? c[1] + '月' + c[2] + '日' : '　月　日');
    B.F3 = v('頻度・要領');
    B.F5 = v('実施日程');
    const spx = [v('特別食_契約コース') && '回数：' + v('特別食_契約コース') + (v('特別食_契約コース') === '個別' && v('原価_月回数') ? '（月' + v('原価_月回数') + '回）' : ''),
      v('特別食_基本食数') && '基本食数：' + v('特別食_基本食数') + '食', v('特別食メニュー') && '希望メニュー：' + v('特別食メニュー'),
      v('特別食_希望曜日') && '希望曜日：' + v('特別食_希望曜日'), v('特別食_NG曜日') && 'NG曜日：' + v('特別食_NG曜日'), v('特別食_指定週') && '指定週：' + v('特別食_指定週')].filter(Boolean).join('　');
    B.A6 = '備考　' + [spx, [v('特別食内容') && '内容：' + v('特別食内容'), v('特別食_備考')].filter(Boolean).join('　')].filter(Boolean).join('\n');
    const cur = v('カレー') === '有', chu = v('中華丼') === '有';
    const yn = (k, o) => (has(k, o) ? '【有】・無' : '有・【無】');
    if (cur) {
      B.C8 = '食数 ' + v('カレー_食数');
      B.F8 = ['寸胴', 'ジャー', 'スープジャー', 'レトルト'].map(o => v('カレー_ルー容器') === o ? '【' + o + '】' : o).join('・');
      B.N8 = ['ジャー', '箱'].map(o => v('カレー_ライス容器') === o ? '【' + o + '】' : o).join('・');
      B.R8 = yn('カレー_付属', 'サラダ'); B.V8 = yn('カレー_付属', 'おかず'); B.Z8 = v('カレー_弁当種類');
      B.F9 = (v('カレー_お玉') || '') + '個';
      B.J9 = yn('カレー_付属', 'みそ汁'); B.N9 = yn('カレー_付属', '福神漬'); B.R9 = yn('カレー_付属', 'カレー皿');
      B.V9 = yn('カレー_付属', 'スプーン'); B.Z9 = yn('カレー_付属', 'しゃもじ');
    }
    if (chu) {
      B.C10 = '食数 ' + v('中華丼_食数');
      B.F10 = ['寸胴', 'ジャー', 'スープジャー'].map(o => v('中華丼_ルー容器') === o ? '【' + o + '】' : o).join('・');
      B.N10 = ['ジャー', '箱'].map(o => v('中華丼_ライス容器') === o ? '【' + o + '】' : o).join('・');
      B.R10 = yn('中華丼_付属', 'サラダ'); B.V10 = yn('中華丼_付属', 'おかず'); B.Z10 = v('中華丼_弁当種類');
      B.F11 = (v('中華丼_お玉') || '') + '個';
      B.J11 = yn('中華丼_付属', 'みそ汁'); B.N11 = yn('中華丼_付属', 'どんぶり'); B.R11 = yn('中華丼_付属', 'しゃもじ');
      B.V11 = yn('中華丼_付属', 'スプーン');
    }
    // ---- 原価・粗利の計算（裏面の下半分）----
    const k = costCalc(v), Y = n => Number(n).toLocaleString('ja-JP');
    const um = on => on ? '【有】 ・ 無' : '有 ・ 【無】';
    k.items.forEach(i => { B['G' + i.row] = um(i.on); B['I' + i.row] = i.on ? String(i.yen) : '0'; });
    B.G22 = um(k.times > 0); B.I22 = String(k.sp); B.G23 = '月　' + (k.times || '　') + '　回';
    B.K16 = Y(k.s1) + '円';
    B.C25 = k.okazu === '特' ? '【特】' : '特'; B.C26 = k.okazu === 'R' ? '【R】' : 'R'; B.E25 = k.okazuYen ? String(k.okazuYen) : '';
    B.C27 = k.rice === '並' ? '【並】' : '並'; B.C28 = k.rice === '大' ? '【大】' : '大'; B.E27 = k.riceYen ? String(k.riceYen) : '';
    B.G25 = Y(k.s2) + '円';
    B.J28 = Y(k.total) + '円';
    if (k.net) {
      B.N15 = '単価（税抜）\n\n' + Y(k.net) + '円' + (k.taxIn ? '\n（税込' + Y(k.raw) + '円）' : '');
      B.P18 = '粗利\n\n' + Y(k.unitProfit) + '円';
    }
    B.P15 = '③原価\n\n' + Y(k.total) + '円';
    if (k.qty) B.S16 = '数量\n\n' + Y(k.qty) + '食';
    if (k.net && k.qty) {
      B.V15 = '売上\n（単価×数量）\n\n\n' + Y(k.sales) + '円';
      B.Y15 = '原価（③×数）\n\n' + Y(k.cost) + '円\n\n' + (Math.round(k.rate * 1000) / 10) + '％';
      B.Y19 = '粗利\n（売上-原価）\n\n' + Y(k.profit) + '円';
      B[{ A: 'T28', B: 'V28', C: 'X28', D: 'Z28' }[k.rank]] = '●';
    }
  }
  return { '表': S, '裏ｖ2': B };
}

if (typeof module !== 'undefined') module.exports = { buildCells };

/** 特別食の原価・粗利計算（裏面の下半分）。get(k) で入力値を読む。画面と申請書で同じ計算を使う */
function costCalc(get) {
  const num = k => { const n = Number(String(get(k) || '').replace(/[,，円個食回\s]/g, '')); return isFinite(n) ? n : 0; };
  const has = (k, o) => String(get(k) || '').split('・').indexOf(o) >= 0;
  const SV = [['寸胴みそ汁', 8, 16], ['練りみそ', 4, 17], ['ふりかけ', 4, 18], ['醤油ソース', 2, 19], ['お茶', 8, 21]];
  const items = SV.map(([name, yen, row]) => ({ name: name, yen: yen, row: row, on: has('原価_サービス品', name) || (name === '醤油ソース' && has('原価_サービス品', '醤油')) }));
  const course = String(get('特別食_契約コース') || '');
  const m = /月(\d+)回/.exec(course);
  const times = m ? +m[1] : (course === '個別' ? num('原価_月回数') : 0);
  const sp = times * 6;
  const s1 = items.reduce((a, i) => a + (i.on ? i.yen : 0), 0) + sp;
  const okazu = get('原価_おかず') || '', rice = get('原価_ライス') || '';
  const okazuYen = okazu === '特' ? 92 : okazu === 'R' ? 97 : 0;
  const riceYen = rice === '並' ? 35 : rice === '大' ? 39 : 0;
  const s2 = okazuYen + riceYen, total = s1 + s2;
  const raw = num('単価_セット');
  const net = raw ? (get('税区分') === '税別' ? raw : Math.floor(raw / 1.08)) : 0;
  const qty = num('基本個数');
  const unitProfit = net ? net - total : 0;
  const sales = net * qty, cost = total * qty, profit = sales - cost;
  const rate = net ? total / net : 0;
  const rank = (net && qty) ? (rate < 0.37 ? (profit >= 4000 ? 'A' : 'C') : (profit >= 4000 ? 'B' : 'D')) : '';
  return { items: items, times: times, sp: sp, s1: s1, okazu: okazu, okazuYen: okazuYen, rice: rice, riceYen: riceYen, s2: s2, total: total,
    raw: raw, net: net, taxIn: get('税区分') !== '税別', qty: qty, unitProfit: unitProfit, sales: sales, cost: cost, profit: profit, rate: rate, rank: rank };
}

/**
 * 元のExcel雛形（.xlsx）の中身（XML）に直接値を書き込む。
 * 書式・罫線・印鑑欄の画像などは一切変えない。GASでもNodeでも動く。
 */

function xmlEsc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function colNum_(ref) {
  const m = /^([A-Z]+)/.exec(ref); let n = 0;
  for (const ch of m[1]) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}
function rowNum_(ref) { return +(/(\d+)$/.exec(ref)[1]); }

/** シートXMLに {セル: 文字} を書き込む */
function fillSheetXml_(xml, cells) {
  Object.keys(cells).forEach(ref => {
    const val = cells[ref];
    const r = rowNum_(ref), c = colNum_(ref);
    const textCell = (style) => '<c r="' + ref + '"' + (style ? ' s="' + style + '"' : '') + ' t="inlineStr"><is><t xml:space="preserve">' + xmlEsc_(val) + '</t></is></c>';
    // 既存セル（空 <c .../> か 中身あり <c ...>...</c>）
    const cellRe = new RegExp('<c r="' + ref + '"([^>]*?)(/>|>[\\s\\S]*?</c>)');
    const m = cellRe.exec(xml);
    if (m) {
      const sm = / s="(\d+)"/.exec(m[1]);
      xml = xml.replace(m[0], textCell(sm && sm[1]));
      return;
    }
    // 行はあるがセルがない → 列順の位置に差し込む
    const rowRe = new RegExp('<row r="' + r + '"([^>]*?)(/>|>([\\s\\S]*?)</row>)');
    const rm = rowRe.exec(xml);
    if (rm) {
      if (rm[2] === '/>') {
        xml = xml.replace(rm[0], '<row r="' + r + '"' + rm[1] + '>' + textCell() + '</row>');
        return;
      }
      const inner = rm[3];
      const parts = inner.match(/<c r="[A-Z]+\d+"[\s\S]*?(?:\/>|<\/c>)/g) || [];
      let out = '', placed = false;
      parts.forEach(p => {
        const pr = /<c r="([A-Z]+\d+)"/.exec(p)[1];
        if (!placed && colNum_(pr) > c) { out += textCell(); placed = true; }
        out += p;
      });
      if (!placed) out += textCell();
      xml = xml.replace(rm[0], '<row r="' + r + '"' + rm[1] + '>' + out + '</row>');
      return;
    }
    // 行もない → 行順の位置に差し込む
    const rows = xml.match(/<row r="(\d+)"/g) || [];
    let after = null;
    rows.forEach(t => { const n = +(/(\d+)/.exec(t)[1]); if (n < r) after = n; });
    const newRow = '<row r="' + r + '">' + textCell() + '</row>';
    if (after === null) xml = xml.replace('<sheetData>', '<sheetData>' + newRow);
    else {
      const prevRe = new RegExp('<row r="' + after + '"[^>]*?(/>|>[\\s\\S]*?</row>)');
      const pm = prevRe.exec(xml);
      xml = xml.replace(pm[0], pm[0] + newRow);
    }
  });
  return xml;
}

/** 1ページに収めて横向きA4で印刷されるようにする */
function fitOnePage_(xml) {
  if (/<pageSetUpPr[^>]*fitToPage/.test(xml)) {
    // 既に設定あり
  } else if (/<sheetPr[^>]*\/>/.test(xml)) {
    xml = xml.replace(/<sheetPr([^>]*)\/>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/></sheetPr>');
  } else if (/<sheetPr[^>]*>/.test(xml)) {
    xml = xml.replace(/<pageSetUpPr[^>]*\/>/, '').replace(/(<sheetPr[^>]*>)/, '$1<pageSetUpPr fitToPage="1"/>');
  } else {
    xml = xml.replace(/(<worksheet[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  }
  xml = xml.replace(/<pageSetup([^>]*?)\/>/, (all, attrs) => {
    attrs = attrs.replace(/ (fitToWidth|fitToHeight|orientation|paperSize|scale)="[^"]*"/g, '');
    return '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"' + attrs + '/>';
  });
  // 用紙の真ん中に印刷する
  if (/<printOptions[^>]*horizontalCentered/.test(xml)) xml = xml.replace(/horizontalCentered="[^"]*"/, 'horizontalCentered="1"');
  else if (/<printOptions/.test(xml)) xml = xml.replace('<printOptions', '<printOptions horizontalCentered="1"');
  else xml = xml.replace('<pageMargins', '<printOptions horizontalCentered="1"/><pageMargins');
  return xml;
}

/**
 * files: { パス: 文字列(XML) } の形の xlsx 中身、sheetsCells: buildCells() の結果
 * シート名 → sheetN.xml の対応は workbook.xml と rels から調べる
 */
function fillXlsxParts(files, sheetsCells) {
  const wb = files['xl/workbook.xml'], rels = files['xl/_rels/workbook.xml.rels'];
  Object.keys(sheetsCells).forEach(name => {
    const cells = sheetsCells[name];
    if (!Object.keys(cells).length) return;
    const sm = new RegExp('<sheet [^>]*name="' + name + '"[^>]*r:id="([^"]+)"').exec(wb);
    if (!sm) return;
    const tm = new RegExp('Id="' + sm[1] + '"[^>]*Target="([^"]+)"').exec(rels) ||
               new RegExp('Target="([^"]+)"[^>]*Id="' + sm[1] + '"').exec(rels);
    const path = 'xl/' + tm[1].replace(/^\/?xl\//, '');
    files[path] = fitOnePage_(fillSheetXml_(files[path], cells));
    // A4横の用紙いっぱいに広がるよう、列の幅を広げる（高さはそのまま）
    files[path] = widenCols_(files[path], name === '表' ? 1.16 : 1.21);
    // 表の備考欄（N20〜N28）は1行ずつ横につなげて、字が途中で切れないようにする
    if (name === '表') files[path] = addMerges_(files[path], [20, 21, 22, 23, 24, 25, 26, 27, 28].map(r => 'N' + r + ':Y' + r));
    fitText_(files, path, cells);
  });
  // 開いたときに数式を再計算させる（計算結果の古いキャッシュ対策）
  files['xl/workbook.xml'] = /<calcPr[^>]*fullCalcOnLoad/.test(wb) ? wb
    : /<calcPr/.test(wb) ? wb.replace(/<calcPr/, '<calcPr fullCalcOnLoad="1"') : wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
  return files;
}

if (typeof module !== 'undefined') module.exports = { fillXlsxParts };

// ===================== 初期設定（最初に1回だけ「setup」を実行） =====================
// 雛形Excel・申請書保存フォルダ・スクリプトプロパティ・シートを自動で用意する
const SPECIAL_SHEET_ID = 'DRIVE_ID_HIDDEN'; // 特別食カレンダー管理システム-v26

function setup() {
  const p = PropertiesService.getScriptProperties();
  const ss = ss_();
  const parents = DriveApp.getFileById(ss.getId()).getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const log = [];

  if (!p.getProperty('TEMPLATE_ID')) {
    const blob = Utilities.newBlob(Utilities.base64Decode(TEMPLATE_B64),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', '新規取引申請書_雛形.xlsx');
    const f = parent.createFile(blob);
    p.setProperty('TEMPLATE_ID', f.getId());
    log.push('雛形を保存しました：' + f.getUrl());
  }
  if (!p.getProperty('OUT_FOLDER_ID')) {
    const fo = parent.createFolder('申請書・写真');
    p.setProperty('OUT_FOLDER_ID', fo.getId());
    log.push('保存フォルダを作りました：' + fo.getUrl());
  }
  if (!p.getProperty('SPECIAL_ID')) {
    p.setProperty('SPECIAL_ID', SPECIAL_SHEET_ID);
    log.push('特別食システムを設定しました');
  }
  // シートを用意
  header_(sheet_(), []);
  staffList_();
  const def = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  // 特別食システムが読めるか確認
  try { log.push('配送コース ' + getCourses().length + '件を読み込めました'); } catch (e) { log.push('特別食システムを読めません：' + e.message); }
  Logger.log(log.join('\n'));
  return log.join('\n');
}

const TEMPLATE_B64 = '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';

/** 確認画面：申請書をPDFにして返す（ドライブの許可がない人も見られるように） */
function adminPdf(code, no) {
  staffByCode_(code);
  const sh = sheet_(), row = findRow_(sh, no);
  const rec = rowRecord_(sh, row);
  const m = String(rec['申請書'] || '').match(/\/d\/([-\w]{20,})/);
  if (!m) throw new Error('申請書がまだできていません');
  // 一度作ったPDFは取っておき、2回目からはすぐ返す（申請書が作り直されたら作り直す）
  const folder = outFolder_(), pname = 'PDF_' + no + '_' + m[1] + '.pdf';
  const hit = folder.getFilesByName(pname);
  while (hit.hasNext()) { const hf = hit.next(); if (!hf.isTrashed()) return Utilities.base64Encode(hf.getBlob().getBytes()); }
  const tok = ScriptApp.getOAuthToken();
  const cp = JSON.parse(UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + m[1] + '/copy', {
    method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + tok },
    payload: JSON.stringify({ name: '（一時）PDF用_' + no, mimeType: 'application/vnd.google-apps.spreadsheet' })
  }).getContentText());
  try {
    // 表（特別食「有」なら裏ｖ2も）だけを残して、1シート1ページにする
    const keep = ['表'].concat(rec['特別食'] === '有' ? ['裏ｖ2'] : []);
    const tss = SpreadsheetApp.openById(cp.id);
    tss.getSheets().forEach(x => { if (keep.indexOf(x.getName()) < 0 && tss.getSheets().length > 1) tss.deleteSheet(x); });
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + cp.id + '/export?format=pdf&size=A4&portrait=false&scale=4&horizontal_alignment=CENTER&vertical_alignment=MIDDLE' +
      '&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED&fzr=false' +
      '&top_margin=0.3&bottom_margin=0.3&left_margin=0.3&right_margin=0.3';
    const pdf = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + tok } }).getBlob();
    const olds = folder.searchFiles("title contains 'PDF_" + no + "_'");
    while (olds.hasNext()) { try { olds.next().setTrashed(true); } catch (e) {} }
    folder.createFile(pdf.setName(pname));
    return Utilities.base64Encode(pdf.getBytes());
  } finally {
    try { DriveApp.getFileById(cp.id).setTrashed(true); } catch (e) {}
  }
}

/** テストを始める：知らせを勝江さんのLINEだけに送り、特別食はテスト用コピーに登録する */
function testOn() {
  const p = PropertiesService.getScriptProperties();
  p.setProperty('TEST_TO', 'U_LINE_ID_HIDDEN');
  p.setProperty('TEST_SPECIAL_ID', 'DRIVE_ID_HIDDEN');
  linePush_('U_LINE_ID_HIDDEN', '【テスト】営業の入力テストの準備ができました。\n\n入力画面\n' + (prop_('PAGES_ON') ? PAGES_URL : APP_URL) + '\n合言葉：TEST_AIKOTOBA_HIDDEN（テスト用の営業）\n\n送信すると、このあとの確認・承認の知らせも、テストのあいだは全部このLINEに届きます。\n特別食「有」で試しても、本番の特別食システムには登録されません。');
  Logger.log('テスト開始');
}
/** テストを終える：知らせを本来の人に戻す */
function testOff() {
  const p = PropertiesService.getScriptProperties();
  p.deleteProperty('TEST_TO');
  p.deleteProperty('TEST_SPECIAL_ID');
  Logger.log('テスト終了');
}

/** テスト：全項目を埋めて送信し、新規カード（PDF）を作る */
function testFullCard() {
  const d = {
    '合言葉':'TEST_AIKOTOBA_HIDDEN','申請日':'2026-11-07','得意先名':'テスト工業株式会社 姫路工場','フリガナ':'てすとこうぎょうかぶしきがいしゃ ひめじこうじょう',
    '前取引メーカー':'○○弁当','得意先担当者':'山田 太郎','役職':'総務課長','TEL':'079-123-4567','FAX':'079-123-4568',
    '納品先郵便番号':'670-0012','納品先住所':'兵庫県姫路市本町68','車両停車位置・地図メモ':'正門から入って右の守衛室前に停車',
    'GoogleマップURL':'https://maps.google.com/?q=34.839,134.693','緯度経度':'34.839,134.693',
    '請求先は納品先と同じ':'別','請求先郵便番号':'670-0940','請求先住所':'兵庫県姫路市三左衛門堀西の町1 本社経理部',
    '請求書の渡し方':'手渡し','手渡し方法':'直接手渡し','手渡し場所':'総務課 受付',
    '取引開始日':'2026-12-01','ドライバー引継日':'2026-11-27','ドライバー配送開始日':'2026-12-01','ドライバー回収開始日':'2026-12-02',
    '現場の場合_終了予定日':'2027-03-31','月交代':'有','受注方法':'電話',
    '弁当種類':'華弁当・華弁当大・夜セット・HOT&COOL（承認が必要）・その他（上長の承認が必要）','弁当種類_その他':'ヘルシー弁当',
    '基本個数':'30','税区分':'税込','単価_セット':'500','単価_おかずのみ':'400','単価_ライスのみ':'150','単価_大ライス':'180','単価_大ライスセット':'550',
    '締日':'31','振込日_月':'翌月','振込日_日':'25','振込手数料':'先方負担','集金日_月':'翌々月','集金日_日':'10',
    '昼食納品曜日':'月・火・水・木・金','夕食納品曜日':'月・水・金','大型連休':'休','カレンダー':'有','IHスイッチ':'保温',
    '備考':'祝日は前日までに連絡あり',
    '昼食_納品コース':'','エリア':'姫路','昼食_納品_前の得意先':'ABC商事','昼食_納品時刻':'11:30','昼食_前の得意先からの所要時間':'10',
    '昼食_回収':'当日','昼食_回収スタート時刻':'14:00','昼食_回収コース':'','昼食_回収_前の得意先':'XYZ製作所',
    '夕食_納品コース':'','夕食_納品_前の得意先':'DEF物流','夕食_納品時刻':'17:30',
    '特別食':'有','特別食システム照合':'新規',
    '寸胴みそ汁':'有','寸胴サイズ':'M（15〜25）','寸胴個数':'2','Sジャー容量':'','平日以外の練りみそ':'練OK',
    '練りみそ':'有（毎日配送）','ふりかけ':'有（まとめ置き）','お箸':'有（毎日配送）',
    'しょうゆ':'有','しょうゆ形状':'スティック','ソース':'有','ソース形状':'ボトル','お茶':'有','お茶容器':'ジャグ','湯呑':'有',
    '汁椀':'貸与','汁椀貸与数':'30','お玉':'有','お玉本数':'2','お玉配送':'貸与','温蔵庫':'有','温蔵庫型番':'HC-100','温蔵庫台数':'1',
    'IH貸与台数':'2','その他貸与物':'保温ジャー 1台',
    '特別食_実施日':'2026-12-10','特別食_契約コース':'個別','特別食_基本食数':'30','特別食メニュー':'カレー・中華丼・豚汁',
    '特別食_希望曜日':'水・金','特別食_NG曜日':'月','特別食_指定週':'第2・第4',
    '島津さんへの事前連絡':'済','島津さん連絡日':'2026-11-05','特別食内容':'カレーと中華丼を交互に','頻度・要領':'月2回、前週金曜までに食数連絡',
    '実施日程':'第2・第4水曜','特別食_備考':'辛さ控えめ希望',
    'カレー':'有','カレー_食数':'30','カレー_ルー容器':'寸胴','カレー_お玉':'2','カレー_ライス容器':'ジャー','カレー_付属':'みそ汁・福神漬・サラダ・スプーン','カレー_弁当種類':'華弁当',
    '中華丼':'有','中華丼_食数':'30','中華丼_ルー容器':'ジャー','中華丼_お玉':'1','中華丼_ライス容器':'箱','中華丼_付属':'みそ汁・どんぶり・スプーン','中華丼_弁当種類':'華弁当大',
    '原価_月回数':'2','原価_サービス品':'寸胴みそ汁・練りみそ・ふりかけ・醤油・ソース・お茶','原価_おかず':'特','原価_ライス':'並',
    '得意先CD':''
  };
  const p = PropertiesService.getScriptProperties();
  Logger.log('TEST_TO=' + p.getProperty('TEST_TO'));
  const r = submit(d, null);
  const sh = sheet_(), row = findRow_(sh, r.no), rec = rowRecord_(sh, row);
  Logger.log('NO=' + r.no + ' FORM=' + rec['申請書']);
  adminPdf('TEST_AIKOTOBA_HIDDEN', r.no);
  const f = outFolder_().getFilesByName('PDF_' + r.no + '_' + String(rec['申請書']).match(/\/d\/([-\w]{20,})/)[1] + '.pdf');
  Logger.log('PDF=' + (f.hasNext() ? f.next().getId() : 'none'));
}

/** 文字が枠からはみ出すセルは、枠に収まるように文字を小さくする（Excelでも、PDFでも同じ見た目になる） */
function fitText_(files, path, cells) {
  let st = files['xl/styles.xml'], xml = files[path];
  if (!st || !xml) return;
  const colN = s => { let n = 0; for (let i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64; return n; };
  const cw = {};
  (xml.match(/<col [^>]*?\/>/g) || []).forEach(t => {
    const mn = +/min="(\d+)"/.exec(t)[1], mx = +/max="(\d+)"/.exec(t)[1], wm = /width="([\d.]+)"/.exec(t);
    for (let i = mn; i <= mx; i++) cw[i] = wm ? +wm[1] : null;
  });
  const dm = /<sheetFormatPr[^>]*defaultColWidth="([\d.]+)"/.exec(xml);
  const dfw = dm ? +dm[1] : 8.43;
  const colPx = c => ((cw[c] !== undefined && cw[c] !== null) ? cw[c] : dfw) * 7 + 5;
  const merges = (xml.match(/<mergeCell ref="[A-Z]+\d+:[A-Z]+\d+"\/>/g) || []).map(t => {
    const m = /ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(t);
    return { c1: colN(m[1]), r1: +m[2], c2: colN(m[3]), r2: +m[4] };
  });
  const inMerge = (c, r) => merges.some(g => c >= g.c1 && c <= g.c2 && r >= g.r1 && r <= g.r2);
  const hasValue = (ref) => { const m = new RegExp('<c r="' + ref + '"[^>]*?(/>|>([\\s\\S]*?)</c>)').exec(xml); return !!(m && m[2] && /<v>|<t[ >]/.test(m[2])); };
  const colL = n => { let s = ''; while (n > 0) { const k = (n - 1) % 26; s = String.fromCharCode(65 + k) + s; n = Math.floor((n - 1) / 26); } return s; };

  const fontsM = /<fonts([^>]*)>([\s\S]*?)<\/fonts>/.exec(st);
  const fonts = fontsM[2].match(/<font\b[^>]*?(?:\/>|>[\s\S]*?<\/font>)/g) || [];
  const xfsM = /<cellXfs([^>]*)>([\s\S]*?)<\/cellXfs>/.exec(st);
  const xfs = xfsM[2].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || [];
  const made = {};
  const sizeOf = f => { const m = /<sz val="([\d.]+)"/.exec(f || ''); return m ? +m[1] : 11; };
  const textW = s => { let u = 0; for (const ch of String(s)) { const k = ch.charCodeAt(0); u += k === 32 ? 0.3 : k < 0x100 ? 0.6 : (k >= 0xff61 && k <= 0xff9f) ? 0.5 : 1; } return u; };

  Object.keys(cells).forEach(ref => {
    const val = String(cells[ref] || '');
    if (!val) return;
    const cm = new RegExp('<c r="' + ref + '"( s="(\\d+)")?').exec(xml);
    if (!cm) return;
    const s = cm[2] ? +cm[2] : 0, xf = xfs[s] || '';
    const fm = /fontId="(\d+)"/.exec(xf), fid = fm ? +fm[1] : 0, sz = sizeOf(fonts[fid]);
    const c = colN(/^[A-Z]+/.exec(ref)[0]), r = +/\d+$/.exec(ref)[0];
    const g = merges.filter(x => x.c1 === c && x.r1 === r)[0];
    let px = 0;
    if (g) for (let i = g.c1; i <= g.c2; i++) px += colPx(i);
    else {
      px = colPx(c);
      if (!/shrinkToFit="1"|wrapText="1"/.test(xf)) for (let i = c + 1; i <= c + 12; i++) { const rf = colL(i) + r; if (cells[rf] !== undefined || inMerge(i, r) || hasValue(rf)) break; px += colPx(i); }
    }
    const need = Math.max.apply(null, val.split('\n').map(textW)) * sz * 96 / 72;
    const avail = (px - 2) * (g ? 0.98 : 0.85);
    if (need <= avail) return;
    const nsz = Math.max(5, Math.floor(sz * avail * 0.94 / need * 2) / 2);
    if (nsz >= sz) return;
    const key = s + '_' + nsz;
    if (made[key] === undefined) {
      const base = fonts[fid] || '<font><sz val="11"/></font>';
      const nf = /<sz val="[\d.]+"\/>/.test(base) ? base.replace(/<sz val="[\d.]+"\/>/, '<sz val="' + nsz + '"/>')
        : base.replace(/^<font\b([^>]*?)\/>$/, '<font$1></font>').replace(/^(<font\b[^>]*>)/, '$1<sz val="' + nsz + '"/>');
      fonts.push(nf);
      let nx = xf || '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
      nx = /fontId="\d+"/.test(nx) ? nx.replace(/fontId="\d+"/, 'fontId="' + (fonts.length - 1) + '"') : nx.replace('<xf ', '<xf fontId="' + (fonts.length - 1) + '" ');
      if (!/applyFont=/.test(nx)) nx = nx.replace('<xf ', '<xf applyFont="1" ');
      xfs.push(nx);
      made[key] = xfs.length - 1;
    }
    xml = xml.replace(new RegExp('<c r="' + ref + '"( s="\\d+")?'), '<c r="' + ref + '" s="' + made[key] + '"');
  });
  if (!Object.keys(made).length) return;
  st = st.replace(fontsM[0], '<fonts' + fontsM[1].replace(/count="\d+"/, 'count="' + fonts.length + '"') + '>' + fonts.join('') + '</fonts>');
  st = st.replace(/<cellXfs([^>]*)>[\s\S]*?<\/cellXfs>/, '<cellXfs' + xfsM[1].replace(/count="\d+"/, 'count="' + xfs.length + '"') + '>' + xfs.join('') + '</cellXfs>');
  files['xl/styles.xml'] = st;
  files[path] = xml;
}

/** テスト：作った申請（受付番号）の新規カードを作り直してPDFにする */
function testRemakeCard() {
  const no = '261107-003';
  const sh = sheet_(), row = findRow_(sh, no);
  makeFormForRow_(row);
  const rec = rowRecord_(sh, row);
  adminPdf('TEST_AIKOTOBA_HIDDEN', no);
  const f = outFolder_().getFilesByName('PDF_' + no + '_' + String(rec['申請書']).match(/\/d\/([-\w]{20,})/)[1] + '.pdf');
  Logger.log('PDF=' + (f.hasNext() ? f.next().getId() : 'none'));
}

/** 列の幅をf倍にする（用紙の左右いっぱいに印刷するため） */
function widenCols_(xml, f) {
  xml = xml.replace(/(<col [^>]*?width=")([\d.]+)(")/g, (all, a, w, b) => a + (Math.round(+w * f * 1000) / 1000) + b);
  xml = xml.replace(/(<sheetFormatPr[^>]*?defaultColWidth=")([\d.]+)(")/, (all, a, w, b) => a + (Math.round(+w * f * 1000) / 1000) + b);
  return xml;
}

/** セルを横につなげる（mergeCell を足す） */
function addMerges_(xml, refs) {
  const add = refs.filter(r => xml.indexOf('<mergeCell ref="' + r + '"') < 0).map(r => '<mergeCell ref="' + r + '"/>').join('');
  if (!add) return xml;
  if (/<mergeCells[^>]*>/.test(xml)) {
    xml = xml.replace(/<mergeCells count="(\d+)"/, (all, c) => '<mergeCells count="' + (+c + add.split('<mergeCell ').length - 1) + '"');
    return xml.replace('</mergeCells>', add + '</mergeCells>');
  }
  return xml.replace('</sheetData>', '</sheetData><mergeCells count="' + (add.split('<mergeCell ').length - 1) + '">' + add + '</mergeCells>');
}

// ===================== 新規営業（名刺 → 営業先リスト・営業記録 → 申請書の自動入力） =====================
const EIGYO_SHEET = '営業先リスト', KIROKU_SHEET = '営業記録';
const EIGYO_HEAD = ['営業先ID', '登録日', '最終訪問日', '営業担当', '会社名', 'フリガナ', '部署', '担当者名', '役職',
  '郵便番号', '住所', '電話', 'FAX', '携帯', 'メール', '名刺画像', '状態', '見込み', '受付番号', 'メモ'];
const KIROKU_HEAD = ['記録ID', '営業先ID', '会社名', '訪問日', '営業担当', '話した内容', '次にやること', '次の訪問予定日', '見込み',
  '今の弁当業者', '今の単価', '今の食数', '今の特別食', '不満・要望', '勧めた弁当', '提案した単価', '試食', '登録日時', '訪問時刻', '緯度経度', '記録方法'];

function eigyoSheet_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); }
  const cur = sh.getLastRow() ? sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0] : [];
  if (!cur.length || cur[0] === '') {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    head.forEach(h => { if (cur.indexOf(h) < 0) { cur.push(h); sh.getRange(1, cur.length).setValue(h).setFontWeight('bold'); } });
  }
  return sh;
}
function eigyoRows_(sh) {
  if (sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => { o[k] = r[j]; }); return o; });
}
function eigyoSet_(sh, row, obj) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  Object.keys(obj).forEach(k => {
    let c = h.indexOf(k) + 1;
    if (!c) { h.push(k); c = h.length; sh.getRange(1, c).setValue(k).setFontWeight('bold'); }
    sh.getRange(row, c).setValue(obj[k] === undefined ? '' : obj[k]);
  });
}
/** 全員分を見られる人（営業責任者・報告） */
function eigyoSeeAll_(me) { return hasRole_(me, '営業責任者') || hasRole_(me, '報告') || hasRole_(me, '社長'); }
function eigyoMe_(code) { const me = staff_(code); if (!me) throw new Error('合言葉が違います'); return me; }
function eigyoNorm_(s) {
  return String(s || '').normalize('NFKC').replace(/株式会社|有限会社|合同会社|\(株\)|\(有\)|㈱|㈲|\s/g, '').toLowerCase();
}
function meishiFolder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('MEISHI_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const parents = outFolder_().getParents();
  const base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const it = base.getFoldersByName('名刺');
  const f = it.hasNext() ? it.next() : base.createFolder('名刺');
  p.setProperty('MEISHI_FOLDER_ID', f.getId());
  return f;
}

/** 画像の文字をGoogleドライブで読み取る（追加料金なし） */
function meishiOcrText_(bytes, tag) {
  const tok = ScriptApp.getOAuthToken();
  const boundary = 'b' + Date.now() + tag;
  const meta = JSON.stringify({ name: '（一時）名刺読み取り_' + tag, mimeType: 'application/vnd.google-apps.document' });
  const body = Utilities.newBlob('--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta +
    '\r\n--' + boundary + '\r\nContent-Type: image/jpeg\r\n\r\n').getBytes()
    .concat(bytes).concat(Utilities.newBlob('\r\n--' + boundary + '--').getBytes());
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=ja', {
    method: 'post', contentType: 'multipart/related; boundary=' + boundary, payload: body,
    headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) throw new Error('名刺の読み取りに失敗しました（' + res.getResponseCode() + '）');
  const docId = JSON.parse(res.getContentText()).id;
  try { return UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + docId + '/export?mimeType=text/plain', { headers: { Authorization: 'Bearer ' + tok } }).getContentText('UTF-8').replace(/^﻿/, ''); }
  finally { try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {} }
}
/** 表と裏の読み取り結果をまとめる（表を優先、表で読めなかった所を裏で補う） */
function meishiFields_(ft, bt) {
  const fields = parseMeishi_(ft);
  if (bt) { const fb = parseMeishi_(bt); Object.keys(fields).forEach(k => { if (!fields[k] && fb[k]) fields[k] = fb[k]; }); }
  return fields;
}
/** 名刺の写真（表・裏）を保存して、文字を読み取る。撮った時点で「名刺」シートに「未登録」で残す */
function eigyoOcr(code, dataUrl, backUrl) {
  const me = eigyoMe_(code);
  const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMdd_HHmmss');
  const one = (url, side) => {
    const bytes = Utilities.base64Decode(String(url).split(',')[1]);
    const img = meishiFolder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', '名刺_' + stamp + '_' + side + '_' + me.name + '.jpg'));
    let text = '';
    try { text = meishiOcrText_(bytes, stamp + side); } catch (e) { Logger.log(e.message); }
    return { url: img.getUrl(), id: img.getId(), text: text };
  };
  const f = one(dataUrl, '表');
  const b = backUrl ? one(backUrl, '裏') : null;
  const fields = meishiFields_(f.text, b ? b.text : '');
  const mid = meishiPending_(me, fields, f, b);
  return { meishiId: mid, front: f.url, frontId: f.id, back: b ? b.url : '', backId: b ? b.id : '', imageUrl: [f.url].concat(b ? [b.url] : []).join('\n'), text: f.text + (b ? '\n---（裏面）---\n' + b.text : ''), fields: fields };
}
/** 撮っただけで、まだ営業先に登録していない名刺を残す */
function meishiPending_(me, fields, f, b) {
  const sh = eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD);
  const row = sh.getLastRow() + 1;
  const mid = 'M' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
  sh.getRange(row, 1).setValue(mid);
  eigyoSet_(sh, row, {
    '営業先ID': '', '会社名': fields['会社名'] || '', '部署': fields['部署'] || '', '担当者名': fields['担当者名'] || '', '役職': fields['役職'] || '',
    '電話': fields['電話'] || '', '携帯': fields['携帯'] || '', 'メール': fields['メール'] || '',
    '表面画像': f.url, '裏面画像': b ? b.url : '', 'もらった日': Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'),
    '営業担当': me.name, '登録日時': now_(), '表面ファイルID': f.id, '裏面ファイルID': b ? b.id : '', '状態': '未登録', '読み取り': JSON.stringify(fields)
  });
  return mid;
}
/** 読み取った文字を、会社名・住所・電話などに分ける（縦書きの名刺・漢数字にも対応） */
function meishiKanjiNum_(s) {
  const D = { '〇': '0', '○': '0', '零': '0', '一': '1', '二': '2', '三': '3', '四': '4', '五': '5', '六': '6', '七': '7', '八': '8', '九': '9' };
  const K = '〇○零一二三四五六七八九';
  s = s.replace(new RegExp('[OoＯ](?=[' + K + ']{2})', 'g'), '〇');
  s = s.replace(new RegExp('([' + K + '0-9])[—–―‐−－](?=[' + K + '0-9])', 'g'), '$1-');
  s = s.replace(new RegExp('([' + K + '0-9]{2,})[十ー]([' + K + '0-9]{3,})', 'g'), '$1-$2');
  s = s.replace(new RegExp('[' + K + ']{3,}', 'g'), m => m.split('').map(c => D[c]).join(''));
  s = s.replace(new RegExp('\\(([' + K + ']{2,5})\\)', 'g'), (m, x) => '(' + x.split('').map(c => D[c]).join('') + ')');
  s = s.replace(/(TEL|FAX|電話|Tel|Fax)\s*[:：]?\s*\(\s*(\d{2,5})\s*\)\s*(\d{1,4})\s*-\s*(\d{3,4})/g, '$1 $2-$3-$4');
  return s;
}
function parseMeishi_(text) {
  const lines = String(text || '').split(/\r?\n/).map(s => meishiKanjiNum_(s.normalize('NFKC')).replace(/\s+/g, ' ').trim()).filter(Boolean);
  const f = { 会社名: '', 部署: '', 担当者名: '', 役職: '', 郵便番号: '', 住所: '', 電話: '', FAX: '', 携帯: '', メール: '' };
  const used = {};
  const take = (i) => { used[i] = 1; return lines[i]; };
  const tel = /0\d{1,4}[-(（) ]?\d{1,4}[-)） ]?\d{3,4}/;
  lines.forEach((l, i) => {
    const m = l.match(/[\w.+-]+@[\w-]+\.[\w.-]+/);
    if (m && !f.メール) { f.メール = m[0]; if (!tel.test(l.replace(m[0], ''))) used[i] = 1; }
    if (/https?:|www\.|URL/i.test(l) && !/[都道府県市区町村].*\d/.test(l)) used[i] = 1;
  });
  const telG = new RegExp(tel.source, 'g');
  const telLine = {};
  lines.forEach((l, i) => {
    if (used[i]) return;
    const body = l.replace(/〒?\s?(?<![\d-])\d{3}-\d{4}(?![\d-])/, ' ');
    let m, last = 0, hit = false;
    telG.lastIndex = 0;
    while ((m = telG.exec(body))) {
      const label = body.slice(last, m.index), num = m[0].replace(/[()（） ]/g, '-').replace(/-+/g, '-').replace(/^-|-$/g, '');
      last = m.index + m[0].length; hit = true;
      if (/fax|ファックス|ファクス|(^|\s)f[.:]?\s*$/i.test(label)) { if (!f.FAX) f.FAX = num; }
      else if (/携帯|mobile|cell|(^|\s)(m|hp)[.:]?\s*$/i.test(label) || /^0[789]0/.test(num)) { if (!f.携帯) f.携帯 = num; }
      else if (!f.電話) f.電話 = num;
    }
    if (hit) telLine[i] = 1;
  });
  // 郵便番号と住所（住所が電話と同じ行でも、TEL より前を住所にする）
  const addrRe = /(都|道|府|県).+(市|区|町|村)|^.{0,6}?(市|郡).+(町|区|村|丁目|番地|\d)/;
  const beforeTel = (l) => l.split(/\s*(TEL|Tel|電話|FAX|Fax|☎)/)[0].replace(/〒?\s?(?<![\d-])\d{3}-\d{4}(?![\d-])/, '').replace(/^[〒\s]+/, '').trim();
  lines.forEach((l, i) => {
    if (f.郵便番号 || used[i]) return;
    const z = l.match(/〒?\s?(?<![\d-])(\d{3})-?(\d{4})(?![\d-])/);
    if (z && (/〒/.test(l) || /[都道府県市区町村]/.test(l) || /^\s*〒?\s?\d{3}-?\d{4}\s*$/.test(l))) {
      f.郵便番号 = z[1] + '-' + z[2];
      const a = beforeTel(l);
      if (a && addrRe.test(a)) { f.住所 = a; used[i] = 1; }
      else if (!telLine[i]) used[i] = 1;
    }
  });
  if (!f.住所) lines.forEach((l, i) => {
    if (f.住所 || used[i]) return;
    const a = beforeTel(l);
    if (a && addrRe.test(a)) {
      f.住所 = a;
      const j = i + 1;
      if (!telLine[i] && lines[j] && !used[j] && !telLine[j] && /ビル|階|F$|号|丁目|番地|\d+-\d+/.test(lines[j])) f.住所 += ' ' + take(j);
      used[i] = 1;
    }
  });
  Object.keys(telLine).forEach(i => { used[i] = 1; });
  const corp = /株式会社|有限会社|合同会社|合資会社|\(株\)|\(有\)|㈱|㈲|法人|組合|協会|金庫|銀行|信用|保険|証券|ホールディングス|工業|製作所|鉄工|商事|商会|商店|産業|建設|運輸|物流|食品|電機|電気|化学|製薬|病院|医院|クリニック|学校|学園|大学|市役所|役場|会館|ホテル|センター/;
  // 会社名：候補が2つ以上あれば最初のものを入れ、ほかは「会社名候補」として画面で選べるようにする
  const corpC = [];
  lines.forEach((l, i) => {
    if (used[i] || !corp.test(l) || l.length > 30) return;
    const nm = l.replace(/\s+\S*(提携|加盟|代理店|グループ|指定)\S*$/, '').trim();
    if (nm && corpC.indexOf(nm) < 0) { corpC.push(nm); used[i] = 1; }
  });
  if (corpC.length) { f.会社名 = corpC[0]; if (corpC.length > 1) f.会社名候補 = corpC.join('／'); }
  const post = /代表取締役社長|代表取締役|取締役|執行役員|副社長|社長|会長|専務|常務|副本部長|本部長|部長代理|副部長|部長|次長|課長代理|課長補佐|課長|係長|支店長代理|副支店長|支店長|主任|主査|主事|参事|調査役|副所長|所長|工場長|店長|室長|センター長|マネージャー|リーダー|チーフ|アドバイザー|コンサルタント|ディレクター|プロデューサー|スーパーバイザー|スペシャリスト|エキスパート|プランナー|理事長|理事|院長|園長|校長|事務長|局長|代表|担当/;
  const dept = /部$|課$|室$|部\s|課\s|グループ|チーム|営業所|支店|工場|事業所|本社|本店|センター/;
  const nameRe = /^[一-鿿々]{1,4}\s?[一-鿿々]{1,4}$/;
  let nameAt = -1;
  lines.forEach((l, i) => {
    if (used[i]) return;
    const p = l.match(post);
    if (p && !f.役職) {
      f.役職 = p[0];
      const restL = l.replace(p[0], '').trim();
      if (restL && dept.test(restL) && !f.部署) f.部署 = restL;
      else if (nameRe.test(restL) && !f.担当者名) { f.担当者名 = restL; nameAt = i; }
      else if (/^[一-鿿々]{1,2}$/.test(restL) && !f.担当者名) {
        // 縦書きで名前が「千」「田英樹」のように次の行へ分かれたとき
        let nm = restL, n = 0;
        for (let j = i + 1; j < lines.length && nm.length < 3 && n < 3; j++) {
          if (used[j]) continue;
          if (!/^[一-鿿々 ]{1,6}$/.test(lines[j])) break;
          const piece = lines[j].replace(/\s/g, '');
          used[j] = 1; n++;
          if (piece.length === 1 && p[0].indexOf(piece) >= 0) continue;
          nm += piece;
        }
        f.担当者名 = nm; nameAt = -2;
      }
      else if (restL && l.length <= 25 && !/\d/.test(l)) f.役職 = l; // 「上席ファイナンシャルアドバイザー」のような長い役職は行ごと
      used[i] = 1;
    } else if (dept.test(l) && !f.部署 && l.length <= 25 && l !== f.会社名) { f.部署 = take(i); }
  });
  lines.forEach((l, i) => {
    if (f.担当者名 || used[i]) return;
    if (nameRe.test(l)) { f.担当者名 = take(i); nameAt = i; }
  });
  // 縦書きで名前が「千 田」「英 英樹」のように分かれたとき、つなげる
  if (f.担当者名 && nameAt !== -2) {
    let nm = /^[一-鿿々]\s[一-鿿々]$/.test(f.担当者名) ? f.担当者名.replace(' ', '') : f.担当者名;
    if (nm.replace(/\s/g, '').length <= 2) {
      for (let j = nameAt + 1; j < lines.length; j++) {
        if (used[j]) continue;
        if (/^[一-鿿々 ]{1,7}$/.test(lines[j])) {
          const tk = lines[j].split(' ').filter(Boolean).filter((t, k, a) => !(a[k + 1] && a[k + 1].indexOf(t) === 0));
          const given = tk.join('');
          if (given && given.length <= 3) { nm = nm + ' ' + given; used[j] = 1; }
        }
        break;
      }
    }
    f.担当者名 = nm;
  }
  if (!f.会社名) lines.forEach((l, i) => { if (!f.会社名 && !used[i] && l.length >= 3 && l.length <= 30 && !post.test(l) && !/\d{3}/.test(l)) f.会社名 = take(i); });
  return f;
}

/** 自分の営業先（営業責任者・報告は全員分） */
function eigyoList(code) {
  const me = eigyoMe_(code);
  nippoSync_(); // 社長のフォームの新しい記録を足す（両方で動かす間）
  const all = eigyoSeeAll_(me);
  return eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD))
    .filter(r => all || r['営業担当'] === me.name)
    .map(r => ({ id: r['営業先ID'], 会社名: r['会社名'], 状態: r['状態'], 見込み: r['見込み'], 最終訪問日: r['最終訪問日'], 営業担当: r['営業担当'], 担当者名: r['担当者名'] }))
    .reverse();
}

/** 1社の中身と、これまでの営業記録 */
function eigyoGet(code, id) {
  const me = eigyoMe_(code);
  const r = eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD)).find(x => x['営業先ID'] === id);
  if (!r) throw new Error('営業先が見つかりません');
  if (!eigyoSeeAll_(me) && r['営業担当'] !== me.name) throw new Error('ほかの営業の営業先です');
  const recs = eigyoRows_(eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD)).filter(x => x['営業先ID'] === id).reverse();
  delete r._row;
  return { company: r, records: recs.map(x => { delete x._row; return x; }), cards: meishiOf_(id) };
}

/** 同じ会社がもうないか（自分の分は中身も、ほかの営業の分は名前だけ） */
function eigyoDupCheck(code, name) {
  const me = eigyoMe_(code);
  const n = eigyoNorm_(name);
  if (n.length < 2) return { mine: [], others: [] };
  const hits = eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD)).filter(r => {
    const m = eigyoNorm_(r['会社名']);
    return m && (m.indexOf(n) >= 0 || n.indexOf(m) >= 0);
  });
  const all = eigyoSeeAll_(me);
  return {
    mine: hits.filter(r => all || r['営業担当'] === me.name).map(r => ({ id: r['営業先ID'], 会社名: r['会社名'], 担当者名: r['担当者名'], 営業担当: r['営業担当'] })),
    others: all ? [] : hits.filter(r => r['営業担当'] !== me.name).map(r => ({ 会社名: r['会社名'], 営業担当: r['営業担当'] }))
  };
}

/** 登録（新しい会社 or 既存の会社に記録を足す）。p = { id, company:{...}, imageUrl, record:{...}, 状態 } */
function eigyoSave(code, p) {
  const me = eigyoMe_(code);
  p = p || {};
  const c = p.company || {}, rec = p.record || {};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD), kh = eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD);
    const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    const visit = rec['訪問日'] ? String(rec['訪問日']).replace(/-/g, '/') : today;
    let id = p.id, row = null;
    if (id) {
      const r = eigyoRows_(sh).find(x => x['営業先ID'] === id);
      if (!r) throw new Error('営業先が見つかりません');
      if (!eigyoSeeAll_(me) && r['営業担当'] !== me.name) throw new Error('ほかの営業の営業先です');
      row = r._row;
      const upd = {};
      ['会社名', 'フリガナ', '部署', '担当者名', '役職', '郵便番号', '住所', '電話', 'FAX', '携帯', 'メール'].forEach(k => {
        if (c[k] !== undefined && String(c[k]).trim() !== '' && String(c[k]).trim() !== r[k]) {
          if (r[k] && p.secondCard && ['担当者名', '役職', '部署', '携帯', 'メール'].indexOf(k) >= 0) return; // 2枚目の名刺は下のメモへ
          upd[k] = String(c[k]).trim();
        }
      });
      if (p.secondCard) {
        const ci = (p.card && p.card.info) || c;
        const add = ['部署', '担当者名', '役職', '携帯', 'メール'].map(k => ci[k] ? ci[k] : '').filter(Boolean).join(' ');
        if (add) upd['メモ'] = (r['メモ'] ? r['メモ'] + '\n' : '') + '名刺（' + visit + '）：' + add;
      }
      if (p.imageUrl) upd['名刺画像'] = (r['名刺画像'] ? r['名刺画像'] + '\n' : '') + p.imageUrl;
      upd['最終訪問日'] = visit;
      if (rec['見込み']) upd['見込み'] = rec['見込み'];
      if (p['状態']) upd['状態'] = p['状態'];
      eigyoSet_(sh, row, upd);
    } else {
      if (!String(c['会社名'] || '').trim()) throw new Error('会社名を入れてください');
      id = 'E' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMddHHmmss');
      row = sh.getLastRow() + 1;
      const o = Object.assign({}, c, {
        '営業先ID': id, '登録日': today, '最終訪問日': visit, '営業担当': me.name,
        '名刺画像': p.imageUrl || '', '状態': p['状態'] || '訪問済み', '見込み': rec['見込み'] || ''
      });
      sh.getRange(row, 1).setValue(id);
      eigyoSet_(sh, row, o);
    }
    if (p.card) meishiAdd_(id, String(c['会社名'] || '').trim() || (eigyoRows_(sh).find(x => x['営業先ID'] === id) || {})['会社名'] || '', p.card, visit, me);
    const hasRec = Object.keys(rec).some(k => k !== '訪問日' && String(rec[k] || '').trim());
    if (hasRec) {
      const kr = kh.getLastRow() + 1;
      kh.getRange(kr, 1).setValue('K' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMddHHmmss'));
      if (rec['訪問時刻']) rec['訪問時刻'] = "'" + rec['訪問時刻']; // 時刻のまま文字で残す
      eigyoSet_(kh, kr, Object.assign({}, rec, {
        '営業先ID': id, '会社名': c['会社名'] || eigyoRows_(sh).find(x => x['営業先ID'] === id)['会社名'],
        '訪問日': visit, '営業担当': me.name, '登録日時': now_()
      }));
      // 社長のフォームの表にも入るように、フォームへ送る（失敗しても登録は止めない）
      try { nippoSendRow_(kh, eigyoRows_(kh).filter(x => x._row === kr)[0], eigyoRows_(sh).filter(x => x['営業先ID'] === id)[0]); } catch (e) {}
    }
    return id;
  } finally { lock.releaseLock(); }
}

/** 申請書の得意先名の候補（自分の営業先リストから） */
function eigyoSuggest(code, q) {
  const me = staff_(code);
  if (!me) return [];
  const n = eigyoNorm_(q);
  if (n.length < 2) return [];
  const all = eigyoSeeAll_(me);
  return eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD))
    .filter(r => (all || r['営業担当'] === me.name) && r['状態'] !== '契約済み' && eigyoNorm_(r['会社名']).indexOf(n) >= 0)
    .slice(0, 8)
    .map(r => { delete r._row; return r; });
}

/** 2026-12-21 点検の穴3：得意先名を手で打った申請でも、申請者の営業先リストに同じ会社が1つだけあれば「申請中」にして受付番号を入れる（登録済のとき「契約済み」に変わる）。
 *  2つ以上あったり、ほかの営業の会社だったりするときは、まちがえないよう何もしない */
function eigyoMarkByName_(tanto, name, no) {
  try {
    const n = eigyoNorm_(name);
    if (n.length < 2) return '';
    const sh = eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD);
    const hit = eigyoRows_(sh).filter(r => r['営業担当'] === tanto && ['契約済み', '見送り'].indexOf(r['状態']) < 0 && !r['受付番号'] && (() => {
      const c = eigyoNorm_(r['会社名']);
      return c && (c === n || (Math.min(c.length, n.length) >= 3 && (c.indexOf(n) >= 0 || n.indexOf(c) >= 0)));
    })());
    if (hit.length !== 1) return hit.length ? '候補が' + hit.length + '件あるので変えていない' : '見つからない';
    eigyoSet_(sh, hit[0]._row, { '状態': '申請中', '受付番号': no });
    return '申請中にした：' + hit[0]['会社名'];
  } catch (e) { Logger.log('営業先の状態の更新に失敗：' + e.message); return 'エラー'; }
}
/** 確かめるだけ（書きかえない）：申請一覧の得意先名から、営業先リストのどの会社が当たるかをログに出す */
function eigyoMarkByNameCheck() {
  const v = sheet_().getDataRange().getDisplayValues(), h = v[0], rows = eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD));
  v.slice(1).forEach(r => {
    const o = {}; h.forEach((k, i) => o[k] = String(r[i]).replace(/^'/, ''));
    const n = eigyoNorm_(o['得意先名']);
    const hit = rows.filter(x => x['営業担当'] === o['申請者'] && ['契約済み', '見送り'].indexOf(x['状態']) < 0 && !x['受付番号'] && (() => { const c = eigyoNorm_(x['会社名']); return c && (c === n || (Math.min(c.length, n.length) >= 3 && (c.indexOf(n) >= 0 || n.indexOf(c) >= 0))); })());
    Logger.log(o['受付番号'] + ' ' + o['得意先名'] + '（' + o['申請者'] + '）→ ' + (hit.length === 1 ? hit[0]['会社名'] + '（今：' + hit[0]['状態'] + '）' : hit.length + '件'));
  });
}
/** 状態を変える（申請 → 申請中、登録済 → 契約済み） */
function eigyoMark_(id, status, no) {
  try {
    const sh = eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD);
    const rows = eigyoRows_(sh);
    const r = id ? rows.find(x => x['営業先ID'] === id) : rows.find(x => no && x['受付番号'] === no);
    if (!r) return;
    const o = { '状態': status };
    if (no) o['受付番号'] = no;
    eigyoSet_(sh, r._row, o);
  } catch (e) { Logger.log('営業先の状態の更新に失敗：' + e.message); }
}

// ----- 取引中の得意先（デリステーションの得意先別早見表より）と照らし合わせる -----
const TORIHIKI_ID = 'DRIVE_ID_HIDDEN';
function torihikiList_() {
  const c = CacheService.getScriptCache(), hit = c.get('torihiki_v1');
  if (hit) return JSON.parse(hit);
  const v = SpreadsheetApp.openById(TORIHIKI_ID).getSheets()[0].getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0]).map(r => [r[0], r[1], r[2]]);
  try { c.put('torihiki_v1', JSON.stringify(v), 21600); } catch (e) {}
  return v;
}
/** 会社名から「取引中」「自分の営業先」「ほかの営業の営業先」を調べる */
function eigyoClassify(code, name) {
  const d = eigyoDupCheck(code, name);
  const n = eigyoNorm_(name);
  d.torihiki = [];
  if (n.length >= 2) {
    const head = n.length >= 4 ? n.slice(0, 4) : '';
    d.torihiki = torihikiList_().filter(t => {
      const m = eigyoNorm_(t[0]);
      return m && (m.indexOf(n) >= 0 || (m.length >= 3 && n.indexOf(m) >= 0) || (head && m.indexOf(head) >= 0));
    }).slice(0, 8).map(t => ({ 顧客名: t[0], コース: t[1], 得意先CD: t[2] }));
  }
  return d;
}

// ----- 名刺の管理（1枚＝1行。表・裏の画像と中の情報をつないでおく） -----
const MEISHI_SHEET = '名刺';
const MEISHI_HEAD = ['名刺ID', '営業先ID', '会社名', '部署', '担当者名', '役職', '電話', '携帯', 'メール',
  '表面画像', '裏面画像', 'もらった日', '営業担当', '登録日時', '表面ファイルID', '裏面ファイルID', '状態', '読み取り', '表面回転', '裏面回転'];
function meishiAdd_(id, companyName, card, visit, me) {
  if (!card || !card.frontId) return;
  const info = card.info || {};
  const sh = eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD);
  const nm = [companyName, info['担当者名']].filter(Boolean).join('_').replace(/[\\/:*?"<>|]/g, '');
  const ren = (fid, side) => { try { DriveApp.getFileById(fid).setName('名刺_' + nm + '_' + side + '.jpg'); } catch (e) {} };
  ren(card.frontId, '表'); if (card.backId) ren(card.backId, '裏');
  const o = {
    '営業先ID': id, '会社名': companyName, '部署': info['部署'] || '', '担当者名': info['担当者名'] || '', '役職': info['役職'] || '',
    '電話': info['電話'] || '', '携帯': info['携帯'] || '', 'メール': info['メール'] || '',
    '表面画像': card.front || '', '裏面画像': card.back || '', 'もらった日': visit, '営業担当': me.name,
    '表面ファイルID': card.frontId, '裏面ファイルID': card.backId || '', '状態': '登録済み'
  };
  const hit = card.meishiId ? eigyoRows_(sh).find(r => r['名刺ID'] === card.meishiId) : null;
  if (hit) { eigyoSet_(sh, hit._row, o); return; }
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 1).setValue('M' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMddHHmmss'));
  eigyoSet_(sh, row, Object.assign(o, { '登録日時': now_() }));
}
function meishiThumb_(fid) {
  if (!fid) return '';
  try {
    const b = DriveApp.getFileById(fid).getThumbnail();
    return b ? 'data:image/png;base64,' + Utilities.base64Encode(b.getBytes()) : '';
  } catch (e) { return ''; }
}
/** 1社の名刺（小さい画像つき） */
function meishiOf_(id) {
  return eigyoRows_(eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD)).filter(r => r['営業先ID'] === id).reverse().map(r => ({
    名刺ID: r['名刺ID'], 部署: r['部署'], 担当者名: r['担当者名'], 役職: r['役職'], 電話: r['電話'], 携帯: r['携帯'], メール: r['メール'],
    もらった日: r['もらった日'], 営業担当: r['営業担当'], frontId: r['表面ファイルID'], backId: r['裏面ファイルID'],
    frontThumb: meishiThumb_(r['表面ファイルID']), backThumb: meishiThumb_(r['裏面ファイルID']), frontRot: Number(r['表面回転']) || 0, backRot: Number(r['裏面回転']) || 0
  }));
}
/** 名刺の画像を大きく見る（見てよい営業先の名刺だけ） */
function eigyoCardImage(code, fid) {
  const me = eigyoMe_(code);
  const r = eigyoRows_(eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD)).find(x => fid && (x['表面ファイルID'] === fid || x['裏面ファイルID'] === fid));
  if (!r) throw new Error('名刺が見つかりません');
  if (!eigyoSeeAll_(me) && r['営業担当'] !== me.name) {
    const c = eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD)).find(x => x['営業先ID'] === r['営業先ID']);
    if (!c || c['営業担当'] !== me.name) throw new Error('ほかの営業の名刺です');
  }
  const b = DriveApp.getFileById(fid).getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}
/** 名刺一覧（自分の分。責任者は全員分）。未登録の名刺を先に出す。q で名前・会社名をしぼる */
function eigyoCards(code, q) {
  const me = eigyoMe_(code);
  const all = eigyoSeeAll_(me);
  const n = eigyoNorm_(q || '');
  const rows = eigyoRows_(eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD))
    .filter(r => (all || r['営業担当'] === me.name) && (!n || eigyoNorm_([r['会社名'], r['担当者名'], r['部署'], r['役職']].join(' ')).indexOf(n) >= 0))
    .reverse();
  return rows.filter(r => r['状態'] === '未登録').concat(rows.filter(r => r['状態'] !== '未登録')).slice(0, 100)
    .map(r => ({ id: r['営業先ID'], mid: r['名刺ID'], 状態: r['状態'] || '登録済み', 会社名: r['会社名'], 担当者名: r['担当者名'], 役職: r['役職'], 部署: r['部署'], 携帯: r['携帯'], 電話: r['電話'], もらった日: r['もらった日'], 営業担当: r['営業担当'] }));
}
/** 未登録の名刺を開く（読み取り結果と画像） */
function eigyoCardGet(code, mid) {
  const me = eigyoMe_(code);
  const r = eigyoRows_(eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD)).find(x => x['名刺ID'] === mid);
  if (!r) throw new Error('名刺が見つかりません');
  if (!eigyoSeeAll_(me) && r['営業担当'] !== me.name) throw new Error('ほかの営業の名刺です');
  let fields = {};
  try { fields = JSON.parse(r['読み取り'] || '{}'); } catch (e) {}
  ['会社名', '部署', '担当者名', '役職', '電話', '携帯', 'メール'].forEach(k => { if (r[k]) fields[k] = r[k]; });
  const data = fid => { if (!fid) return ''; const b = DriveApp.getFileById(fid).getBlob(); return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); };
  return { meishiId: mid, fields: fields, front: r['表面画像'], back: r['裏面画像'], frontId: r['表面ファイルID'], backId: r['裏面ファイルID'],
    frontData: data(r['表面ファイルID']), backData: data(r['裏面ファイルID']), frontRot: Number(r['表面回転']) || 0, backRot: Number(r['裏面回転']) || 0, imageUrl: [r['表面画像'], r['裏面画像']].filter(Boolean).join('\n') };
}
/** 1回だけ：前からある名刺を「名刺」シートに入れる（営業先リストの名刺画像・撮っただけの写真） */
function meishiMigrate() {
  const sh = eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD);
  const cards = eigyoRows_(sh);
  cards.forEach(r => { if (!r['状態']) eigyoSet_(sh, r._row, { '状態': r['営業先ID'] ? '登録済み' : '未登録' }); });
  const known = {}; cards.forEach(r => { known[r['表面ファイルID']] = 1; known[r['裏面ファイルID']] = 1; });
  const idOf = u => ((String(u).match(/\/d\/([\w-]+)/) || [])[1] || '');
  eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD)).forEach(c => {
    const urls = String(c['名刺画像'] || '').split(/\s+/).filter(Boolean);
    if (!urls.length || known[idOf(urls[0])]) return;
    const fid = idOf(urls[0]), bid = urls[1] ? idOf(urls[1]) : '';
    meishiAdd_(c['営業先ID'], c['会社名'], { front: urls[0], back: urls[1] || '', frontId: fid, backId: bid, info: c }, c['登録日'], { name: c['営業担当'] });
    known[fid] = 1;
  });
  // 撮っただけで登録されなかった写真（表と裏の組）
  const files = []; const it = meishiFolder_().getFiles();
  while (it.hasNext()) { const f = it.next(); const m = f.getName().match(/^名刺_(\d{6}_\d{6})_(表|裏)_(.+)\.jpg$/); if (m && !known[f.getId()]) files.push({ f: f, stamp: m[1], side: m[2], who: m[3] }); }
  const stamps = Array.from(new Set(files.map(x => x.stamp))).sort();
  stamps.forEach(st => {
    const fr = files.find(x => x.stamp === st && x.side === '表'); if (!fr) return;
    const bk = files.find(x => x.stamp === st && x.side === '裏');
    const ft = meishiOcrText_(fr.f.getBlob().getBytes(), 'mig' + st), bt = bk ? meishiOcrText_(bk.f.getBlob().getBytes(), 'mig' + st + 'b') : '';
    const fields = meishiFields_(ft, bt);
    meishiPending_({ name: fr.who }, fields, { url: fr.f.getUrl(), id: fr.f.getId() }, bk ? { url: bk.f.getUrl(), id: bk.f.getId() } : null);
    Logger.log(st + ' ' + JSON.stringify(fields));
  });
}

// ----- 営業日報（営業記録を1日分まとめる） -----
function nippoDay_(v) {
  const s = String(v || '').trim().replace(/-/g, '/');
  const m = s.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})/);
  return m ? m[1] + '/' + ('0' + m[2]).slice(-2) + '/' + ('0' + m[3]).slice(-2) : '';
}
/** その日の日報。who を渡すとその人だけ（見られる人の分だけ） */
function nippoData_(day, names) {
  const recs = eigyoRows_(eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD)).filter(r => nippoDay_(r['訪問日']) === day);
  const comp = eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD));
  const cards = eigyoRows_(eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD)).filter(r => nippoDay_(r['もらった日']) === day);
  const newC = comp.filter(r => nippoDay_(r['登録日']) === day);
  const all = names || Array.from(new Set(recs.map(r => r['営業担当']).concat(newC.map(r => r['営業担当']))));
  return all.map(n => ({
    name: n,
    recs: recs.filter(r => r['営業担当'] === n).map(r => {
      const c = comp.find(x => x['営業先ID'] === r['営業先ID']) || {};
      return { id: r['営業先ID'], 会社名: r['会社名'], 新規: nippoDay_(c['登録日']) === day, 見込み: r['見込み'], 話した内容: r['話した内容'], 次にやること: r['次にやること'], 次の訪問予定日: r['次の訪問予定日'], 今の弁当業者: r['今の弁当業者'], 提案した単価: r['提案した単価'], 試食: r['試食'], 訪問時刻: r['訪問時刻'] || '', 緯度経度: r['緯度経度'] || '' };
    }).sort((a, b) => String(a.訪問時刻 || '99').localeCompare(String(b.訪問時刻 || '99'))),
    newCompanies: newC.filter(r => r['営業担当'] === n).length,
    cards: cards.filter(r => r['営業担当'] === n).length
  }));
}
/** 画面用：日報（営業は自分の分、責任者・報告は全員分） */
function eigyoNippo(code, day) {
  const me = eigyoMe_(code);
  day = nippoDay_(day) || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  if (!eigyoSeeAll_(me) && !hasRole_(me, '社長')) return { day: day, all: false, groups: nippoData_(day, [me.name]) }; // 動き（止まった所・道すじ）は管理者だけ（2026-12-04 勝江さん）
  const sales = roleHolders_('営業').map(s => s.name);
  const g = nippoData_(day, null);
  sales.forEach(n => { if (!g.some(x => x.name === n)) g.push({ name: n, recs: [], newCompanies: 0, cards: 0 }); });
  if (!gpsViewer_(me)) { g.forEach(x => { x.gps = null; }); return { day: day, all: true, groups: g }; } // 営業責任者は訪問の記録だけ・軌跡は見せない（2026-12-16 勝江さん）
  return { day: day, all: true, groups: gpsAdd_(g, day) };
}
/** 軌跡（動き・道すじ）を見られる人＝報告・社長だけ。営業責任者（福田さん）は見られない（2026-12-16 勝江さん「福田さんにもみれなくしてね」） */
function gpsViewer_(me) { return !!me && (hasRole_(me, '報告') || hasRole_(me, '社長')); }
// 軌跡（動き・道すじ）を出すのは営業さんだけ。勝江さん・配送員（エリア長）・社長・事務所は出さない・残さない（2026-12-11 勝江さんの指示）
function gpsTargetS_(s) { return !!s && hasRole_(s, '営業') && !['報告', '社長', '事務所', 'エリア長', '配送', '配送員'].some(r => hasRole_(s, r)); }
function gpsTarget_(name) { return gpsTargetS_(staffList_().find(s => s.name === name)); }
function gpsAdd_(groups, day) { groups.forEach(x => { if (!gpsTarget_(x.name)) { x.gps = null; return; } try { x.gps = gpsDay_(x.name, day, x.recs); delete x.gps.path; } catch (e) { x.gps = null; } }); return groups; }
/** 毎日夕方：営業責任者と報告の人にLINEで日報を送る（時間の決まりは setupNippo） */
function nippoDaily() {
  const now = new Date();
  const day = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd');
  const wd = '日月火水木金土'.charAt(Number(Utilities.formatDate(now, 'Asia/Tokyo', 'u')) % 7);
  const sales = roleHolders_('営業').map(s => s.name);
  const g = nippoData_(day, null);
  sales.forEach(n => { if (!g.some(x => x.name === n)) g.push({ name: n, recs: [], newCompanies: 0, cards: 0 }); });
  const total = g.reduce((a, x) => a + x.recs.length, 0);
  if (!total && (wd === '日' || wd === '土')) return; // 休みの日で記録がなければ送らない
  const lines = ['【営業日報】' + day.slice(5).replace('/', '月').replace(/^0/, '') + '日（' + wd + '）　訪問 ' + total + '件'];
  g.forEach(x => {
    lines.push('');
    lines.push('■' + x.name + (x.recs.length ? '　訪問' + x.recs.length + '件' + (x.newCompanies ? '（新しい会社' + x.newCompanies + '）' : '') : '　記録なし'));
    x.recs.forEach(r => {
      lines.push('・' + (r.訪問時刻 ? r.訪問時刻 + ' ' : '') + r.会社名 + (r.見込み ? '（' + r.見込み.charAt(0) + '）' : '') + (r.新規 ? '［新］' : ''));
      if (r.話した内容) lines.push('　' + String(r.話した内容).replace(/\s+/g, ' ').slice(0, 60));
      if (r.次にやること) lines.push('　次：' + String(r.次にやること).replace(/\s+/g, ' ').slice(0, 40) + (r.次の訪問予定日 ? '（' + nippoDay_(r.次の訪問予定日).slice(5) + '）' : ''));
    });
    if (gpsTarget_(x.name)) { try { gpsLines_(gpsDay_(x.name, day, x.recs)).forEach(l => lines.push('\u0001' + l)); } catch (e) {} } // 軌跡の行には印を付け、見られる人（報告・社長）にだけ送る（2026-12-16）
  });
  const bodyAll = lines.map(l => l.replace(/^\u0001/, '')).join('\n');
  const bodyNoGps = lines.filter(l => l.charAt(0) !== '\u0001').join('\n');
  const to = roleHolders_('営業責任者').concat(roleHolders_('報告')).concat(roleHolders_('社長')).filter((s, i, a) => a.findIndex(t => t.name === s.name) === i);
  to.forEach(s => {
    const body = gpsViewer_(s) ? bodyAll : bodyNoGps;
    const link = (prop_('PAGES_ON') ? PAGES_URL : APP_URL) + '?nippo=1&k=' + encodeURIComponent(s.code) + (prop_('PAGES_ON') ? '&openExternalBrowser=1' : '');
    const text = body.slice(0, 4500) + '\n\nくわしく：' + link;
    const testTo = prop_('TEST_TO');
    try {
      if (testTo && !hasRole_(s, '社長')) { linePush_(testTo, '【テスト・本来は ' + s.name + ' さん宛】\n' + text); return; }
      if (s.line && prop_('LINE_TOKEN')) { linePush_(s.line, text); return; }
    } catch (e) {}
    if (s.mail) MailApp.sendEmail(s.mail, '営業日報 ' + day, text);
  });
}
/** 日報を毎日決まった時間に送る仕掛けを置く（1回だけ実行。時間はスクリプトプロパティ NIPPO_HOUR、2026-11-13 勝江さんが17時に決定） */
function setupNippo() {
  PropertiesService.getScriptProperties().setProperty('NIPPO_HOUR', '17');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'nippoDaily').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('nippoDaily').timeBased().atHour(Number(prop_('NIPPO_HOUR') || 17)).nearMinute(0).everyDays(1).inTimezone('Asia/Tokyo').create();
  console.log('日報の自動送信：毎日' + prop_('NIPPO_HOUR') + '時', ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction()).join(','));
}


// ===================== 配送エリア判定（新規営業してよい場所か） =====================
// 今の配送ルート（GPSの走行記録）と今の得意先の位置から、新規のお客さんが「配送エリア内」かを判定する。
// ・ルートから500m以内 → エリア内（現在の配送ルートでそのあたりを何時ごろ通っているかも出す）
// ・ルートの記録がないコースは、そのコースの今の得意先から500m以内 → エリア内
// ・どれにも入らない → エリア外（そのエリアのエリア長に相談）
// データはGoogleドライブ「新規取引申請アプリ」フォルダの「配送エリア判定データ（ルートと通過時刻）.json」
const AREA_DATA_FILE_ID = 'DRIVE_ID_HIDDEN';
const AREA_LIMIT_M = 500;
const AREA_RECENT_DAYS = 60; // 判定に使うレポサクの記録は直近60日分だけ（コースの組み替えがあるため）

function areaData_() {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('areaData_n') || 0);
  if (n) {
    const parts = cache.getAll(Array.from({ length: n }, (_, i) => 'areaData_' + i));
    const s = Array.from({ length: n }, (_, i) => parts['areaData_' + i] || '').join('');
    if (s.length) { try { return JSON.parse(s); } catch (e) {} }
  }
  const s = DriveApp.getFileById(AREA_DATA_FILE_ID).getBlob().getDataAsString('UTF-8');
  try {
    const size = 90000, put = {};
    let i = 0;
    for (let p = 0; p < s.length; p += size) put['areaData_' + (i++)] = s.slice(p, p + size);
    put['areaData_n'] = String(i);
    cache.putAll(put, 21600);
  } catch (e) {}
  return JSON.parse(s);
}

/** 2点間の距離（m） */
function areaDist_(la1, lo1, la2, lo2) {
  const x = (lo2 - lo1) * Math.PI / 180 * Math.cos((la1 + la2) / 2 * Math.PI / 180);
  const y = (la2 - la1) * Math.PI / 180;
  return 6371000 * Math.sqrt(x * x + y * y);
}
/** 点から線分までの距離（m）と、線分上のいちばん近い位置の割合 t */
function areaSeg_(la, lo, a, b) {
  const k = Math.cos(la * Math.PI / 180);
  const ax = (a[1] - lo) * k, ay = a[0] - la, bx = (b[1] - lo) * k, by = b[0] - la;
  const dx = bx - ax, dy = by - ay, L = dx * dx + dy * dy;
  let t = L ? -(ax * dx + ay * dy) / L : 0;
  t = Math.max(0, Math.min(1, t));
  const px = ax + t * dx, py = ay + t * dy;
  return { d: Math.sqrt(px * px + py * py) * Math.PI / 180 * 6371000, t: t };
}
function areaHm_(m) { m = Math.round(m); return Math.floor(m / 60) + ':' + ('0' + (m % 60)).slice(-2); }
function areaKm_(m) { return m < 30 ? 'すぐ近く' : m < 1000 ? '約' + (Math.round(m / 10) * 10) + 'm' : '約' + (m / 1000).toFixed(1) + 'km'; }

/** 判定の本体（合言葉なし。中からだけ使う） */
function judgeArea_(lat, lng) {
  lat = Number(lat); lng = Number(lng);
  if (!isFinite(lat) || !isFinite(lng)) throw new Error('場所がわかりません');
  const D = areaData_();
  // コースごとに、ルートからの一番近い距離と、500m以内を通った時刻
  const byCourse = {};
  D.r.forEach(r => {
    const p = r.p;
    let best = Infinity;
    const times = [];
    for (let i = 0; i + 1 < p.length; i++) {
      const a = p[i], b = p[i + 1];
      // 遠い区間は細かく計算しない
      if (Math.abs(a[0] - lat) > 0.05 && Math.abs(b[0] - lat) > 0.05) continue;
      const s = areaSeg_(lat, lng, a, b);
      if (s.d < best) best = s.d;
      if (s.d <= AREA_LIMIT_M) times.push(a[2] + (b[2] - a[2]) * s.t);
    }
    const c = byCourse[r.c] || (byCourse[r.c] = { course: r.c, dist: Infinity, times: [], day: r.d });
    if (best < c.dist) { c.dist = best; c.day = r.d; }
    c.times = c.times.concat(times);
  });
  // 今の得意先からの距離（ルートの記録がないコースのため）
  const custByCourse = {};
  D.k.forEach(k => {
    const d = areaDist_(lat, lng, k[0], k[1]);
    const c = custByCourse[k[2]];
    if (!c || d < c.dist) custByCourse[k[2]] = { course: k[2], dist: d };
  });

  // レポサクの停車記録（得意先に着いた時刻）。コースごとに500m以内の得意先と時刻
  const stopByCourse = {};
  const since = Utilities.formatDate(new Date(Date.now() - AREA_RECENT_DAYS * 864e5), 'Asia/Tokyo', 'yyyy-MM-dd');
  let latest = '';
  areaStops_().forEach(r => {
    if (r[1] < since) return;
    if (r[1] > latest) latest = r[1];
    const d = areaDist_(lat, lng, r[3], r[4]);
    if (d > AREA_LIMIT_M) return;
    const c = stopByCourse[r[0]] || (stopByCourse[r[0]] = { course: r[0], dist: Infinity, times: [], days: {}, names: {} });
    if (d < c.dist) { c.dist = d; c.near = r[5]; }
    c.times.push(r[2]); c.days[r[1]] = 1; c.names[r[5]] = (c.names[r[5]] || 0) + 1;
  });
  const stopHits = Object.keys(stopByCourse).map(k => stopByCourse[k]).sort((a, b) => a.dist - b.dist);

  const routeHits = Object.keys(byCourse).map(k => byCourse[k]).filter(c => c.dist <= AREA_LIMIT_M).sort((a, b) => a.dist - b.dist);
  const custHits = Object.keys(custByCourse).map(k => custByCourse[k])
    .filter(c => c.dist <= AREA_LIMIT_M && !byCourse[c.course]).sort((a, b) => a.dist - b.dist);

  const md_ = d => d ? Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10)) : '';
  const note = '※ ' + (latest ? md_(since) + '〜' + md_(latest) + 'のレポサクの記録' : 'これまでの走行記録') +
    'をもとにした目安です。今日現在はコースや時刻が変わっている可能性があり、確実ではありません。お客さんに約束する前に、エリア長に確認してください。';
  const lines = [];
  if (stopHits.length || routeHits.length || custHits.length) {
    stopHits.slice(0, 3).forEach(c => {
      const t = c.times.sort((a, b) => a - b);
      const groups = [[t[0], t[0]]];
      t.slice(1).forEach(x => { const g = groups[groups.length - 1]; if (x - g[1] > 30) groups.push([x, x]); else g[1] = x; });
      const when = groups.map(g => g[1] - g[0] >= 10 ? areaHm_(g[0]) + '〜' + areaHm_(g[1]) : areaHm_(g[0])).join('、') + 'ごろ';
      const days = Object.keys(c.days).sort();
      const last = days[days.length - 1].slice(5).replace('-', '/').replace(/^0/, '').replace('/0', '/');
      lines.push(c.course + '：一番近い得意先「' + c.near + '」まで' + areaKm_(c.dist) + '。現在の配送ルートでは、このあたりに ' + when + ' に着いています（レポサクの記録 ' + days.length + '日分・最新 ' + last + '）');
    });
    routeHits.slice(0, Math.max(0, 3 - Math.min(stopHits.length, 3))).forEach(c => {
      const t = c.times.sort((a, b) => a - b);
      let when = '';
      if (t.length) {
        // 30分以上あいていれば、行きと帰りなど別の時間として分けて出す
        const groups = [[t[0], t[0]]];
        t.slice(1).forEach(x => { const g = groups[groups.length - 1]; if (x - g[1] > 30) groups.push([x, x]); else g[1] = x; });
        when = groups.map(g => g[1] - g[0] >= 10 ? areaHm_(g[0]) + '〜' + areaHm_(g[1]) : areaHm_(g[0])).join('、') + 'ごろ';
      }
      // 走行記録の日付が直近60日より古いときは、時刻は出さない（コースが変わっているかもしれないため）
      const dm = String(c.day || '').match(/(\d+)\/(\d+)/);
      let old = true;
      if (dm) {
        const now = new Date(Date.now() + 9 * 3600e3);
        let y = now.getUTCFullYear();
        const dd = new Date(Date.UTC(y, Number(dm[1]) - 1, Number(dm[2])));
        if (dd > now) dd.setUTCFullYear(y - 1);
        old = (now - dd) > AREA_RECENT_DAYS * 864e5;
      }
      lines.push(c.course + '：現在の配送ルートから' + areaKm_(c.dist) + (when && !old ? '。現在の配送ルートでは、このあたりを ' + when + ' に通っています（' + c.day + 'の記録）' : '（' + c.day + 'の走行記録。古いので時刻は出していません）'));
    });
    custHits.filter(c => !stopByCourse[c.course]).slice(0, Math.max(0, 4 - lines.length)).forEach(c => {
      lines.push(c.course + '：今の得意先から' + areaKm_(c.dist) + '（このコースは通る時刻の記録がまだありません）');
    });
    lines.push(note);
    const first = stopHits[0] || routeHits[0] || custHits[0];
    const area = areaOfCourse(first.course);
    return { inArea: true, course: first.course, area: area, dist: Math.round(first.dist), lines: lines,
      title: '配送エリア内です。新規営業OKです', summary: 'エリア内（' + first.course + ' ' + areaKm_(first.dist) + '）' };
  }
  // エリア外：一番近いコースとエリア長
  const all = Object.keys(byCourse).map(k => byCourse[k]).concat(Object.keys(custByCourse).map(k => custByCourse[k]))
    .sort((a, b) => a.dist - b.dist);
  const near = all[0];
  const area = near ? areaOfCourse(near.course) : '';
  const chiefs = area ? roleHolders_('エリア長', area).map(s => s.name) : [];
  const who = (area ? area + 'エリアの' : '') + 'エリア長' + (chiefs.length ? '（' + chiefs.join('・') + 'さん）' : '');
  if (near) lines.push('一番近いのは ' + near.course + '（' + areaKm_(near.dist) + '）');
  lines.push(who + 'に相談してください');
  lines.push(note);
  return { inArea: false, course: near ? near.course : '', area: area, dist: near ? Math.round(near.dist) : null, lines: lines,
    title: '配送エリアの外です', summary: 'エリア外（' + (near ? near.course + ' ' + areaKm_(near.dist) : '近くのコースなし') + '）' };
}

/** 画面から：緯度・経度で判定 */
function checkArea(code, lat, lng) {
  if (!staff_(code)) throw new Error('合言葉が違います');
  return judgeArea_(lat, lng);
}
/** 画面から：住所で判定（名刺から読んだ住所など） */
function checkAreaByAddress(code, address) {
  if (!staff_(code)) throw new Error('合言葉が違います');
  address = String(address || '').trim();
  if (!address) throw new Error('住所がありません');
  const geo = Maps.newGeocoder().setLanguage('ja').setRegion('jp').setBounds(34.15, 134.25, 35.70, 135.47);
  let res = geo.geocode(address);
  if ((!res.results || !res.results.length) && !/兵庫|大阪|岡山|京都/.test(address)) res = geo.geocode(address + ' 兵庫県');
  if (!res.results || !res.results.length) throw new Error('住所から場所が見つかりませんでした');
  const loc = res.results[0].geometry.location;
  const out = judgeArea_(loc.lat, loc.lng);
  out.lat = loc.lat; out.lng = loc.lng;
  return out;
}

// ===================== レポサクの停車記録（毎日の行動ログ） =====================
// 会社パソコンのChromeでレポサクを開き、行動ログ（どの得意先に何時に着いたか）をここへ送ってもらう。
// 送られた記録はドライブ「新規取引申請アプリ」フォルダの「配送エリア判定_停車記録.json」にためる（直近1年分）。
const AREA_STOPS_KEY = 'KEY_HIDDEN';
const AREA_STOPS_DAYS = 365;
const AREA_STOPS_NAME = '配送エリア判定_停車記録.json';

function areaStopsFile_(create) {
  const id = prop_('STOPS_FILE_ID');
  if (id) { try { return DriveApp.getFileById(id); } catch (e) {} }
  if (!create) return null;
  const folder = DriveApp.getFileById(AREA_DATA_FILE_ID).getParents().next();
  const f = folder.createFile(AREA_STOPS_NAME, '[]', 'application/json');
  PropertiesService.getScriptProperties().setProperty('STOPS_FILE_ID', f.getId());
  return f;
}
function areaStops_() {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('areaStops_n') || 0);
  if (n) {
    const parts = cache.getAll(Array.from({ length: n }, (_, i) => 'areaStops_' + i));
    const s = Array.from({ length: n }, (_, i) => parts['areaStops_' + i] || '').join('');
    if (s.length) { try { return JSON.parse(s); } catch (e) {} }
  }
  const f = areaStopsFile_(false);
  const s = f ? f.getBlob().getDataAsString('UTF-8') : '[]';
  try {
    const size = 90000, put = {};
    let i = 0;
    for (let p = 0; p < s.length; p += size) put['areaStops_' + (i++)] = s.slice(p, p + size);
    put['areaStops_n'] = String(i || 0);
    cache.putAll(put, 21600);
  } catch (e) {}
  return JSON.parse(s || '[]');
}
/**
 * 画面の外（レポサクのページ）から：停車記録を受け取ってためる
 * rows: [[コース, 日付yyyy-mm-dd, 着いた時刻(分), 緯度, 経度, 得意先名], ...]
 */
function saveStops(key, rows) {
  if (key !== AREA_STOPS_KEY) throw new Error('キーが違います');
  if (!Array.isArray(rows)) throw new Error('データがありません');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const f = areaStopsFile_(true);
    let all = [];
    try { all = JSON.parse(f.getBlob().getDataAsString('UTF-8') || '[]'); } catch (e) {}
    const keyOf = r => r[0] + '|' + r[1] + '|' + r[2] + '|' + r[5];
    const seen = {};
    all.forEach(r => { seen[keyOf(r)] = 1; });
    let added = 0;
    rows.forEach(r => {
      if (!Array.isArray(r) || r.length < 6) return;
      const rec = [String(r[0]), String(r[1]).slice(0, 10), Math.round(Number(r[2])), Math.round(Number(r[3]) * 1e5) / 1e5, Math.round(Number(r[4]) * 1e5) / 1e5, String(r[5])];
      if (!isFinite(rec[2]) || !isFinite(rec[3]) || !isFinite(rec[4]) || !rec[3] || !rec[4]) return;
      const k = keyOf(rec);
      if (seen[k]) return;
      seen[k] = 1; all.push(rec); added++;
    });
    const limit = Utilities.formatDate(new Date(Date.now() - AREA_STOPS_DAYS * 864e5), 'Asia/Tokyo', 'yyyy-MM-dd');
    all = all.filter(r => r[1] >= limit);
    f.setContent(JSON.stringify(all));
    try {
      const cache = CacheService.getScriptCache(), n = Number(cache.get('areaStops_n') || 0);
      cache.removeAll(['areaStops_n'].concat(Array.from({ length: n }, (_, i) => 'areaStops_' + i)));
    } catch (e) {}
    const days = {};
    all.forEach(r => { days[r[1]] = 1; });
    return { added: added, total: all.length, latest: Object.keys(days).sort().pop() || '' };
  } finally {
    lock.releaseLock();
  }
}

// ===================== 合言葉の申し込み（本人が作る → 勝江さん（報告）が承認） =====================
// 担当者シートに「有効＝申請中」で入れ、承認されたら空欄（使える）、見送りなら「却下」にする。
const SELF_ROLES = ['営業', 'ドライバー', '社長'];
function staffRaw_() {
  staffList_(); // 担当者シートがなければ作る
  const sh = ss_().getSheetByName(STAFF_SHEET);
  const v = sh.getDataRange().getDisplayValues();
  return { sh: sh, rows: v.slice(1).map((r, i) => ({ row: i + 2, name: String(r[0]).trim(), code: String(r[1]).trim(), role: String(r[2]).trim(), st: String(r[5]).trim() })) };
}
/** 画面から：自分で合言葉をつくって申し込む */
function registerStaff(name, code, role) {
  name = String(name || '').replace(/\s+/g, ' ').trim();
  code = String(code || '').trim();
  role = String(role || '').trim();
  if (name.length < 2) throw new Error('名前をフルネームで入れてください');
  if (code.length < 4) throw new Error('合言葉は4文字以上にしてください');
  if (/\s/.test(code)) throw new Error('合言葉に空白は使えません');
  if (SELF_ROLES.indexOf(role) < 0) throw new Error('役割を選んでください');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const S = staffRaw_();
    if (S.rows.some(r => r.code === code)) throw new Error('その合言葉はほかの人が使っています。別の合言葉にしてください');
    S.sh.appendRow([name, "'" + code, role, '', '', '申請中', '']);
  } finally {
    lock.releaseLock();
  }
  try {
    mailRole_('報告', '【合言葉の申し込み】' + name + ' さん（' + role + '）',
      name + ' さんから、新規取引アプリの合言葉の申し込みがありました。\n役割：' + role + '\n確認画面の一番上「合言葉の申し込み」で承認してください。');
  } catch (e) {}
  return { status: 'pending' };
}
/** 画面から：この合言葉の状態（使える・承認待ち・見送り） */
function staffStatus(code) {
  code = String(code || '').trim();
  if (!code) return { status: 'none' };
  if (code.indexOf('tsu_') === 0) { const p = passWho_(code); return p ? { status: 'ok', name: p.name, role: p.role } : { status: 'none' }; } // 2026-12-18 通行証で開いた手帳（部長のホームの「事務所の動き」など）も本人として通す
  const r = staffRaw_().rows.filter(x => x.code === code)[0];
  if (!r) return { status: 'none' };
  if (r.st === '申請中') return { status: 'pending', name: r.name };
  if (r.st === '却下') return { status: 'rejected', name: r.name };
  if (r.st === '無効') return { status: 'off', name: r.name };
  return { status: 'ok', name: r.name, role: r.role };
}
/** 確認画面：承認待ちの申し込み（報告の役割の人＝勝江さんだけ） */
function adminStaffRequests(code) {
  const me = staffByCode_(code);
  if (!hasRole_(me, '報告')) return [];
  return staffRaw_().rows.filter(r => r.st === '申請中').map(r => ({ row: r.row, name: r.name, role: r.role }));
}
/** 確認画面：申し込みを承認する／見送る */
function adminStaffDecide(code, row, ok) {
  const me = staffByCode_(code);
  if (!hasRole_(me, '報告')) throw new Error('合言葉を承認できるのは勝江さん（報告）だけです');
  const S = staffRaw_();
  const r = S.rows.filter(x => x.row === Number(row))[0];
  if (!r || r.st !== '申請中') throw new Error('この申し込みはもう処理されています');
  S.sh.getRange(r.row, 6).setValue(ok ? '' : '却下');
  return ok ? r.name + ' さんの合言葉を使えるようにしました' : r.name + ' さんの申し込みを見送りました';
}

// ----- 名刺の向き（表・裏それぞれ、0/90/180/270度） -----
function eigyoCardRotate(code, fid, deg) {
  const me = eigyoMe_(code);
  const sh = eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD);
  const r = eigyoRows_(sh).find(x => fid && (x['表面ファイルID'] === fid || x['裏面ファイルID'] === fid));
  if (!r) throw new Error('名刺が見つかりません');
  if (!eigyoSeeAll_(me) && r['営業担当'] !== me.name) throw new Error('ほかの営業の名刺です');
  const col = r['表面ファイルID'] === fid ? '表面回転' : '裏面回転';
  const d = ((Number(deg) || 0) % 360 + 360) % 360;
  eigyoSet_(sh, r._row, { [col]: d });
  return d;
}

// ----- 現在地のまわりの会社・事業所（Googleの会社さがし Places。勝江さんのGoogleでログインして使う。キーなし） -----
function mapNearby(lat, lng) {
  lat = Number(lat); lng = Number(lng);
  if (!isFinite(lat) || !isFinite(lng)) throw new Error('現在地がわかりませんでした');
  const dist = (a, b) => { const k = Math.PI / 180, x = (b.lng - a.lng) * k * Math.cos((a.lat + b.lat) / 2 * k), y = (b.lat - a.lat) * k; return Math.round(Math.sqrt(x * x + y * y) * 6371000); };
  const here = { lat: lat, lng: lng }, seen = {}, out = [];
  const proj = prop_('PLACES_PROJECT');
  // 無料の回数（Nearby Search Pro：月5,000回）をこえないよう、月4,500回で止める
  const LIMIT = Number(prop_('PLACES_MONTH_LIMIT') || 4500);
  const key = 'PLACES_COUNT_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMM');
  let canUse = false;
  if (proj) {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const p = PropertiesService.getScriptProperties(), n = Number(p.getProperty(key) || 0);
      if (n < LIMIT) { p.setProperty(key, String(n + 1)); canUse = true; }
    } finally { lock.releaseLock(); }
  }
  if (proj && canUse) {
    const res = UrlFetchApp.fetch('https://places.googleapis.com/v1/places:searchNearby', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Goog-User-Project': proj,
        // 電話番号を取ると無料が月1,000回に減るので取らない（Proの項目だけ）
        'X-Goog-FieldMask': 'places.displayName,places.formattedAddress,places.location,places.primaryTypeDisplayName' },
      payload: JSON.stringify({ languageCode: 'ja', regionCode: 'JP', maxResultCount: 20, rankPreference: 'DISTANCE',
        excludedTypes: ['restaurant', 'cafe', 'convenience_store', 'parking', 'bus_station', 'train_station', 'transit_station', 'atm', 'gas_station', 'park', 'tourist_attraction', 'lodging', 'bar', 'fast_food_restaurant', 'public_bathroom'],
        locationRestriction: { circle: { center: { latitude: lat, longitude: lng }, radius: 500 } } })
    });
    if (res.getResponseCode() !== 200) throw new Error('会社さがしに失敗しました（' + res.getResponseCode() + '）' + res.getContentText().slice(0, 120));
    (JSON.parse(res.getContentText()).places || []).forEach(p => {
      const name = p.displayName && p.displayName.text; if (!name || seen[name]) return; seen[name] = 1;
      if (!(p.primaryTypeDisplayName && p.primaryTypeDisplayName.text)) return; // 種類のないもの（地名・窓口など）は出さない
      const fa = String(p.formattedAddress || '').replace(/^日本、\s*/, '');
      const z = fa.match(/〒?(\d{3}-\d{4})/);
      out.push({ name: name, lat: p.location.latitude, lng: p.location.longitude, d: dist(here, { lat: p.location.latitude, lng: p.location.longitude }),
        zip: z ? z[1] : '', address: fa.replace(/^〒\d{3}-\d{4}\s*/, ''), tel: '', kind: (p.primaryTypeDisplayName && p.primaryTypeDisplayName.text) || '' });
    });
  }
  if (!out.length) {
    try {
      (Maps.newGeocoder().setLanguage('ja').setRegion('jp').reverseGeocode(lat, lng).results || []).slice(0, 6).forEach(r => {
        const c = r.address_components.find(a => a.types.indexOf('establishment') >= 0 || a.types.indexOf('point_of_interest') >= 0 || a.types.indexOf('premise') >= 0);
        if (!c) return; const nm = c.long_name; if (seen[nm] || /^[\d０-９]|丁目|番/.test(nm)) return; seen[nm] = 1;
        const L = r.geometry.location;
        out.push({ name: nm, lat: L.lat, lng: L.lng, d: dist(here, { lat: L.lat, lng: L.lng }), address: String(r.formatted_address || '').replace(/^日本、\s*/, '').replace(/^〒\d{3}-\d{4}\s*/, ''), zip: '', tel: '', kind: '' });
      });
    } catch (e) {}
  }
  const res2 = out.sort((a, b) => a.d - b.d);
  if (proj && !canUse && res2.length) res2.push({ name: '（今月の会社さがしは無料の回数に達したので、来月まで地図の住所だけ出します）', lat: lat, lng: lng, d: 0, address: '', zip: '', tel: '', kind: '' });
  return res2;
}
/** 候補を選んだとき：その場所の郵便番号・住所・地図の画像 */
function mapPlace(lat, lng, name) {
  lat = Number(lat); lng = Number(lng);
  const r = (Maps.newGeocoder().setLanguage('ja').setRegion('jp').reverseGeocode(lat, lng).results || [])[0];
  let zip = '', address = '';
  if (r) {
    const c = r.address_components.find(a => a.types.indexOf('postal_code') >= 0); zip = c ? c.long_name : '';
    address = String(r.formatted_address || '').replace(/^日本、\s*/, '').replace(/^〒\d{3}-\d{4}\s*/, '');
  }
  let img = '';
  try { img = 'data:image/png;base64,' + Utilities.base64Encode(Maps.newStaticMap().setSize(640, 320).setLanguage('ja').setZoom(17).setCenter(lat, lng).addMarker(lat, lng).getBlob().getBytes()); } catch (e) {}
  return { name: name || '', zip: zip, address: address, lat: lat, lng: lng, img: img,
    url: 'https://www.google.com/maps/search/?api=1&query=' + lat + ',' + lng };
}

/** まとめ報告（2026-11-16 追加）：相棒の「報告係」から、報告の役割の人（勝江さん）のLINEへ送る。送り元は報告専用のLINE公式アカウント「cocoa」（スクリプトプロパティ COCOA_TOKEN） */
function sendKatsueReport(key, text) {
  if (key !== AREA_STOPS_KEY) throw new Error('キーが違います');
  const token = prop_('COCOA_TOKEN');
  if (!token) throw new Error('cocoaの合鍵（COCOA_TOKEN）がまだ入っていません');
  const to = roleHolders_('報告').filter(s => s.line);
  if (!to.length) throw new Error('報告の役割の人のLINEが登録されていません');
  to.forEach(s => {
    const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ to: s.line, messages: [{ type: 'text', text: String(text || '').slice(0, 4900) }] })
    });
    if (r.getResponseCode() !== 200) throw new Error('cocoaからのLINE送信失敗 ' + r.getContentText());
  });
  return to.length + '人に送りました（cocoa）';
}

// ===== 営業の位置記録（アンドロイドの「位置記録」アプリから届く） =====
// 記録するのは、平日の決まった時間だけ（スクリプトプロパティで変えられる）
//   GPS_START 例 '08:00'  GPS_END 例 '18:00'  GPS_EVERY 何分ごと（例 5）  GPS_DAYS 例 '月火水木金'
//   GPS_LUNCH 例 '12:00-13:00'（昼休み）  GPS_HOME 例 '34.83,134.69'（会社の場所。ここにいる時間は空白に数えない）
const GPS_SHEET = '位置記録';
const GPS_HEAD = ['受信日時', '営業担当', '記録日', '記録時刻', '緯度', '経度', '精度m', '電池', '端末'];

/** アプリが最初と毎回の送信で使う：記録する時間などの決まりを返す */
function gpsSettings_() {
  return {
    start: prop_('GPS_START') || '08:00',
    end: prop_('GPS_END') || '18:00',
    every: Number(prop_('GPS_EVERY') || 5),
    days: prop_('GPS_DAYS') || '月火水木金'
  };
}

/** アプリから位置を受け取る。points = [{t: ミリ秒, la, lo, ac, b}]。合言葉で本人を確かめる */
function gpsPut(code, points, device) {
  const me = eigyoMe_(code);
  if (!gpsTargetS_(me)) return { saved: 0, name: me.name, settings: gpsSettings_(), record: false }; // 営業さん以外の位置は残さない（2026-12-11）
  const pts = (points || []).filter(p => p && isFinite(p.la) && isFinite(p.lo) && isFinite(p.t)).slice(0, 2000);
  if (pts.length) {
    const sh = eigyoSheet_(GPS_SHEET, GPS_HEAD);
    const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    const rows = pts.map(p => {
      const d = new Date(Number(p.t));
      return [now, me.name, Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd'), Utilities.formatDate(d, 'Asia/Tokyo', 'HH:mm:ss'),
        Number(p.la), Number(p.lo), Math.round(Number(p.ac) || 0), p.b == null ? '' : Math.round(Number(p.b)), String(device || '').slice(0, 60)];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
  return { saved: pts.length, name: me.name, settings: gpsSettings_() };
}

/** アプリの「つながるか確かめる」ボタン用 */
function gpsHello(code) {
  const me = eigyoMe_(code);
  // 位置を記録するのは営業の人だけ（営業責任者・エリア長などは記録しない）
  return { name: me.name, role: me.role, record: gpsTargetS_(me), settings: gpsSettings_() };
}

function gpsDist_(a, b) {
  const R = 6371000, r = Math.PI / 180;
  const dLa = (b.la - a.la) * r, dLo = (b.lo - a.lo) * r;
  const x = Math.sin(dLa / 2) * Math.sin(dLa / 2) + Math.cos(a.la * r) * Math.cos(b.la * r) * Math.sin(dLo / 2) * Math.sin(dLo / 2);
  return 2 * R * Math.asin(Math.sqrt(x));
}
function gpsHM_(min) { const h = Math.floor(min / 60), m = Math.round(min % 60); return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m; }
function gpsMin_(hms) { const p = String(hms || '').split(':'); return p.length < 2 ? NaN : Number(p[0]) * 60 + Number(p[1]) + (Number(p[2]) || 0) / 60; }
function gpsLen_(min) { min = Math.round(min); return min >= 60 ? Math.floor(min / 60) + '時間' + (min % 60 ? (min % 60) + '分' : '') : min + '分'; }

/** その日のその人の点（精度の悪いものは除く） */
function gpsPoints_(name, day) {
  const sh = ss_().getSheetByName(GPS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return eigyoRows_(sh).filter(r => r['営業担当'] === name && nippoDay_(r['記録日']) === day)
    .map(r => ({ m: gpsMin_(r['記録時刻']), la: Number(r['緯度']), lo: Number(r['経度']), ac: Number(r['精度m']) || 0, b: r['電池'] }))
    .filter(p => isFinite(p.m) && isFinite(p.la) && isFinite(p.lo) && p.ac <= 300)
    .sort((a, b) => a.m - b.m)
    .filter((p, i, a) => i === 0 || p.m - a[i - 1].m > 0.2);
}

/**
 * 一日の動きをまとめる
 *  - 止まっていた所（同じ所に10分以上）と、そこに営業記録があるか
 *  - 記録の空白（20分以上、位置が届いていない）
 *  - 営業記録の場所の近くに行った跡がない訪問
 */
function gpsDay_(name, day, recs, pts) {
  pts = pts || gpsPoints_(name, day);
  const set = gpsSettings_();
  const out = { n: pts.length, stays: [], gaps: [], noVisitStays: [], mismatch: [], km: 0, first: '', last: '', blankMin: 0 };
  if (!pts.length) return out;
  out.first = gpsHM_(pts[0].m); out.last = gpsHM_(pts[pts.length - 1].m);
  let km = 0;
  for (let i = 1; i < pts.length; i++) {
    const d = gpsDist_(pts[i - 1], pts[i]), dt = Math.max(0.5, pts[i].m - pts[i - 1].m);
    if (d / dt < 2500) km += d; // 時速150kmを超えるものは位置の飛び
  }
  out.km = Math.round(km / 100) / 10;
  // 昼休み（この時間に重なった分は空白に数えない）
  const lu = String(prop_('GPS_LUNCH') || '12:00-13:00').split('-').map(gpsMin_);
  const offLunch = (a, b) => (b - a) - Math.max(0, Math.min(b, lu[1]) - Math.max(a, lu[0]));
  // 記録の空白
  const gapMin = Math.max(20, set.every * 3);
  for (let i = 1; i < pts.length; i++) {
    const dt = pts[i].m - pts[i - 1].m;
    if (dt >= gapMin && offLunch(pts[i - 1].m, pts[i].m) >= gapMin) out.gaps.push({ from: gpsHM_(pts[i - 1].m), to: gpsHM_(pts[i].m), min: Math.round(dt), moved: Math.round(gpsDist_(pts[i - 1], pts[i])) });
  }
  // 止まっていた所：まとまりの中心から150m以内が続く
  const R = 150;
  let cur = null;
  const close = () => {
    if (cur && cur.to - cur.from >= 10) out.stays.push(cur);
    cur = null;
  };
  pts.forEach(p => {
    if (cur && gpsDist_({ la: cur.la, lo: cur.lo }, p) <= R && p.m - cur.to < gapMin) {
      cur.n++; cur.la += (p.la - cur.la) / cur.n; cur.lo += (p.lo - cur.lo) / cur.n; cur.to = p.m;
    } else { close(); cur = { from: p.m, to: p.m, la: p.la, lo: p.lo, n: 1 }; }
  });
  close();
  // 営業記録と照らし合わせる
  const visits = (recs || []).map(r => {
    const ll = String(r.緯度経度 || '').split(',').map(Number);
    return { 会社名: r.会社名, m: gpsMin_(r.訪問時刻), la: ll[0], lo: ll[1], hasPos: ll.length === 2 && isFinite(ll[0]) && isFinite(ll[1]) };
  });
  const home = prop_('GPS_HOME') ? prop_('GPS_HOME').split(',').map(Number) : null;
  out.stays = out.stays.map(s => {
    const v = visits.filter(v => v.hasPos ? gpsDist_({ la: v.la, lo: v.lo }, s) <= 400 : (isFinite(v.m) && v.m >= s.from - 15 && v.m <= s.to + 15));
    const atHome = home && gpsDist_({ la: home[0], lo: home[1] }, s) <= 300;
    return { from: gpsHM_(s.from), to: gpsHM_(s.to), min: Math.round(s.to - s.from), work: Math.round(offLunch(s.from, s.to)), la: Math.round(s.la * 1e6) / 1e6, lo: Math.round(s.lo * 1e6) / 1e6,
      visit: v.map(x => x.会社名).join('・'), home: !!atHome };
  });
  out.noVisitStays = out.stays.filter(s => !s.visit && !s.home && s.work >= 30);
  out.mismatch = visits.filter(v => v.hasPos && isFinite(v.m)).filter(v => {
    const near = pts.filter(p => Math.abs(p.m - v.m) <= 30);
    if (!near.length) return false; // その時間に位置がない（空白のほうで分かる）
    return !near.some(p => gpsDist_(p, { la: v.la, lo: v.lo }) <= 500);
  }).map(v => ({ 会社名: v.会社名, 時刻: gpsHM_(v.m) }));
  out.blankMin = out.gaps.reduce((a, g) => a + g.min, 0) + out.noVisitStays.reduce((a, s) => a + s.work, 0);
  // 地図用に間引いた点
  const step = Math.max(1, Math.ceil(pts.length / 80));
  out.path = pts.filter((p, i) => i % step === 0 || i === pts.length - 1).map(p => [Math.round(p.la * 1e5) / 1e5, Math.round(p.lo * 1e5) / 1e5]);
  return out;
}

/** 日報のLINEに足す数行 */
function gpsLines_(g) {
  if (!g || !g.n) return ['　動き：位置の記録なし'];
  const L = ['　動き：' + g.first + '〜' + g.last + '　約' + g.km + 'km　止まった所 ' + g.stays.length + 'か所'];
  if (g.gaps.length) L.push('　⚠位置が届いていない時間：' + g.gaps.map(x => x.from + '〜' + x.to).join('、'));
  if (g.noVisitStays.length) L.push('　⚠営業記録のない滞在：' + g.noVisitStays.map(x => x.from + '〜' + x.to + '（' + gpsLen_(x.min) + '）').join('、'));
  if (g.mismatch.length) L.push('　⚠記録の場所に行った跡がない訪問：' + g.mismatch.map(x => x.時刻 + ' ' + x.会社名).join('、'));
  return L;
}

/** 日報の画面の地図（Googleの地図画像。APIキーは使わない） */
function gpsMap(code, name, day) {
  const me = eigyoMe_(code);
  if (!gpsViewer_(me)) throw new Error('見られません'); // 道すじの地図は報告・社長だけ（2026-12-16 営業責任者も外した）
  day = nippoDay_(day);
  const recs = (nippoData_(day, [name])[0] || {}).recs || [];
  const g = gpsDay_(name, day, recs);
  if (!g.n) return '';
  const map = Maps.newStaticMap().setSize(640, 640).setLanguage('ja').setMapType(Maps.StaticMap.Type.ROADMAP);
  map.setPathStyle(4, '0x1A73E8CC', null).beginPath();
  g.path.forEach(p => map.addPoint(p[0], p[1]));
  map.endPath();
  g.stays.forEach((s, i) => {
    const color = s.home ? Maps.StaticMap.Color.GRAY : s.visit ? Maps.StaticMap.Color.GREEN : (s.work >= 30 ? Maps.StaticMap.Color.RED : Maps.StaticMap.Color.ORANGE);
    map.setMarkerStyle(Maps.StaticMap.MarkerSize.MID, color, String((i + 1) % 10));
    map.addMarker(s.la, s.lo);
  });
  return 'data:image/png;base64,' + Utilities.base64Encode(map.getBlob().getBytes());
}

// ===================== 営業の地図（営業先・訪問 ＋ 競合を見た）2026-12-03 =====================
// 新規営業の「🗺 地図」画面に出す中身。営業は自分の営業先だけ、営業責任者・報告・社長は全員分。
// 「競合を見た」の記録は、営業責任者・報告・社長だけに出す（営業には見せない。2026-12-03 勝江さん）。
// 位置は営業先の住所から出す（Apps Script標準の住所検索・キー不要）。調べた位置は新しいシート「地図の位置」に控える。
const RIVAL_BOOK_ID = 'DRIVE_ID_HIDDEN'; // 競合を見た 記録
const MAPPOS_SHEET = '地図の位置';
const HOME_LATLNG = [34.9082, 134.7436]; // 会社（香寺）。ここで「登録」した訪問の位置は使わない

/** 業者名のゆれをそろえる */
function mapRival_(s) {
  const t = String(s || '').normalize('NFKC').replace(/\s/g, '');
  if (!t) return '未記入';
  if (/^(なし|無し|ない|不明|-|ー|必要|未定)$/.test(t) || /取っていない|とっていない/.test(t)) return 'なし';
  if (/ひでかつ|秀勝|ヒデカツ/.test(t)) return '秀勝';
  if (/はやし|林|ハヤシ/.test(t)) return 'はやし';
  if (/浜の家|浜乃家|はまのや/.test(t)) return '浜の家';
  if (/朝日|あさひ|アサヒ/.test(t)) return '朝日給食';
  if (/谷口|たにぐち/.test(t)) return '谷口';
  if (/花梨|かりん/.test(t)) return 'ランチ花梨';
  return 'その他';
}
/** 「１０食」「30.0」「1日30食」→ 数 */
function mapNum_(s) {
  const t = String(s || '').normalize('NFKC').replace(/,/g, '');
  const m = t.match(/(\d+(?:\.\d+)?)\s*食/) || t.match(/\d+(?:\.\d+)?/);
  return m ? Math.round(Number(m[1] || m[0])) : 0;
}
/** 住所 → 市町（エリアのまとめ用） */
function mapCity_(a) {
  const t = String(a || '').normalize('NFKC').replace(/^〒?\d{3}-?\d{4}\s*/, '').replace(/^(兵庫県|大阪府|岡山県|京都府)/, '');
  const m = t.match(/^(.+?郡)?(.+?[市町村])/);
  if (m) return m[2];
  const k = ['丹波篠山', '加古川', 'たつの', '姫路', '高砂', '相生', '明石', '神戸', '三田', '加西', '加東', '西脇', '小野', '三木', '丹波', '宍粟', '赤穂'].find(x => t.indexOf(x) === 0);
  if (k) return k + '市';
  if (/^(福崎|市川|神河)/.test(t)) return t.slice(0, 2) + '町';
  return t ? '（市町が不明）' : '（住所なし）';
}
/** 住所の位置（控えがあればそれを使う） */
function mapGeo_(addr, cache, add) {
  const a = String(addr || '').normalize('NFKC').trim();
  if (!a) return null;
  if (cache[a]) return cache[a];
  if (add.length >= 40) return null; // 1回で調べるのは40件まで（残りは次に開いたとき）
  let hit = null;
  try {
    const geo = Maps.newGeocoder().setLanguage('ja').setRegion('jp').setBounds(34.15, 134.25, 35.70, 135.47);
    let res = geo.geocode(a);
    if ((!res.results || !res.results.length) && !/兵庫|大阪|岡山|京都/.test(a)) res = geo.geocode('兵庫県' + a);
    if (res.results && res.results.length) {
      const r = res.results[0], loc = r.geometry.location;
      hit = [loc.lat, loc.lng, (r.geometry.location_type === 'ROOFTOP' || r.geometry.location_type === 'RANGE_INTERPOLATED') ? '住所どおり' : '町名までの目安'];
    }
  } catch (e) {}
  if (!hit) hit = [0, 0, '見つからない'];
  cache[a] = hit; add.push([a, hit[0], hit[1], hit[2], new Date()]);
  return hit;
}
function mapPosCache_() {
  const ss = ss_();
  let sh = ss.getSheetByName(MAPPOS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(MAPPOS_SHEET);
    sh.getRange(1, 1, 1, 5).setValues([['住所', '緯度', '経度', '確からしさ', '調べた日']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const cache = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => { if (r[0]) cache[String(r[0])] = [Number(r[1]), Number(r[2]), r[3]]; });
  return { sh: sh, cache: cache };
}
function mapNear_(ll, p, m) {
  return Math.hypot((ll[0] - p[0]) * 111000, (ll[1] - p[1]) * 91000) < m;
}

/** 地図の中身 */
function eigyoMapData(code) {
  const me = eigyoMe_(code);
  nippoSync_();
  const all = eigyoSeeAll_(me);
  const test = /テスト/.test(me.name);
  const pos = mapPosCache_(), add = [];

  // 営業記録（訪問）を営業先ごとに
  const recs = {};
  eigyoRows_(eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD)).forEach(r => {
    const id = r['営業先ID']; if (!id) return;
    (recs[id] = recs[id] || []).push(r);
  });
  const dkey = r => String(r['訪問日'] || '').replace(/-/g, '/') + ' ' + String(r['訪問時刻'] || '') + ' ' + String(r['登録日時'] || '');

  // 営業先（同じ会社名は1つにまとめる）
  const byName = {};
  eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD)).forEach(c => {
    const tanto = c['営業担当'] || '';
    if (!all && tanto !== me.name) return;
    if (!test && /テスト/.test(tanto + c['会社名'])) return;
    const rs = (recs[c['営業先ID']] || []).slice().sort((a, b) => dkey(a) < dkey(b) ? -1 : 1);
    const k = eigyoNorm_(c['会社名']) + '|' + tanto;
    const o = byName[k] || (byName[k] = { ids: [], name: c['会社名'], tanto: tanto, addr: '', state: '', recs: [] });
    o.ids.push(c['営業先ID']);
    if (c['住所']) o.addr = c['住所'];
    if (c['状態']) o.state = c['状態'];
    if (c['見込み']) o.mikomi = c['見込み'];
    o.recs = o.recs.concat(rs);
  });
  const prospects = [];
  Object.keys(byName).forEach(k => {
    const o = byName[k];
    o.recs.sort((a, b) => dkey(a) < dkey(b) ? -1 : 1);
    const last = o.recs[o.recs.length - 1] || {};
    const pick = f => { for (let i = o.recs.length - 1; i >= 0; i--) if (String(o.recs[i][f] || '').trim()) return String(o.recs[i][f]).trim(); return ''; };
    let ll = null, src = '';
    const g = mapGeo_(o.addr, pos.cache, add);
    if (g && g[0]) { ll = [g[0], g[1]]; src = g[2]; }
    if (!ll) { // 住所で出せないときは、現地で残した訪問の場所（会社で登録したものは使わない）
      for (let i = o.recs.length - 1; i >= 0; i--) {
        const p = String(o.recs[i]['緯度経度'] || '').split(',').map(Number);
        if (p.length === 2 && p[0] && p[1] && !mapNear_(p, HOME_LATLNG, 300)) { ll = p; src = '訪問した場所'; break; }
      }
    }
    const rawRival = pick('今の弁当業者');
    const mik = String(o.mikomi || pick('見込み') || '').charAt(0); // 営業先の見込み（今のランク）を先に見る
    prospects.push({
      name: o.name, tanto: o.tanto, state: o.state || '訪問済み', mikomi: mik,
      rival: mapRival_(rawRival), rivalRaw: rawRival,
      meals: mapNum_(pick('今の食数')), mealsRaw: pick('今の食数'), price: pick('今の単価'),
      last: String(last['訪問日'] || '').slice(0, 10), visits: o.recs.length,
      next: pick('次にやること'), nextDay: String(pick('次の訪問予定日')).slice(0, 10), talk: String(last['話した内容'] || '').slice(0, 120),
      addr: o.addr, city: mapCity_(o.addr), lat: ll ? ll[0] : null, lng: ll ? ll[1] : null, pos: src
    });
  });

  // 競合を見た（ドライバーの記録）
  const sightings = [];
  if (all) try { // 営業には見せない（2026-12-03 勝江さん）
    const sh = SpreadsheetApp.openById(RIVAL_BOOK_ID).getSheetByName('記録');
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().forEach(r => {
        if (!r[5] && !r[6]) return;
        let lat = Number(r[8]), lng = Number(r[9]), src = '見た場所';
        if (!lat || !lng) { const g = mapGeo_(r[7], pos.cache, add); if (g && g[0]) { lat = g[0]; lng = g[1]; src = g[2]; } }
        sightings.push({
          day: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Tokyo', 'yyyy/MM/dd') : String(r[1] || ''),
          who: String(r[2] || ''), office: String(r[3] || ''), course: String(r[4] || ''),
          rival: ['なし', '未記入'].indexOf(mapRival_(r[5])) >= 0 ? 'その他' : mapRival_(r[5]), rivalRaw: String(r[5] || ''),
          name: String(r[6] || ''), addr: String(r[7] || ''), city: mapCity_(r[7]),
          meals: String(r[10] || ''), memo: String(r[11] || '').slice(0, 120),
          lat: lat || null, lng: lng || null, pos: src
        });
      });
    }
  } catch (e) {}

  // 競合を見かけた（配送員さんのホームのボタン、2026-12-10）。管理者だけ
  if (all) try {
    const ksh = SpreadsheetApp.openById(KYOGO_BOOK).getSheetByName('競合の見かけ');
    if (ksh && ksh.getLastRow() > 1) {
      const kv = ksh.getRange(1, 1, ksh.getLastRow(), 13).getDisplayValues(), kh = kv[0], kc = n => kh.indexOf(n);
      const fix = { 'ひでかつ': '秀勝', 'いけのや': '池の家', '仕出しはやし': 'はやし', '谷口給食': '谷口' };
      for (let i = 1; i < kv.length; i++) {
        const x = kv[i], b = x[kc('弁当屋')]; if (!b) continue;
        const rv = mapRival_(fix[b] || b);
        sightings.push({
          day: String(x[kc('日時')]).slice(0, 10), who: x[kc('見かけた人')], office: x[kc('営業所')], course: '',
          rival: ['なし', '未記入'].indexOf(rv) >= 0 ? 'その他' : rv, rivalRaw: b,
          name: x[kc('会社名')] || '（会社名なし）', addr: '', city: x[kc('市')] || '', meals: x[kc('だいたいの食数')],
          memo: '配送員さんのホームの「競合を見かけた」から', lat: Number(x[kc('緯度')]) || null, lng: Number(x[kc('経度')]) || null, pos: '見かけた場所'
        });
      }
    }
  } catch (e) {}

  if (add.length) { try { pos.sh.getRange(pos.sh.getLastRow() + 1, 1, add.length, 5).setValues(add); } catch (e) {} }

  // エリア（市町）ごとのまとめ
  const area = {};
  const A = c => area[c] || (area[c] = { city: c, n: 0, open: 0, won: 0, rivals: {}, seen: 0 });
  prospects.forEach(p => {
    const a = A(p.city); a.n++;
    if (p.state === '契約済み') a.won += p.meals;
    else if (p.state !== '見送り') { a.open += p.meals; a.rivals[p.rival] = (a.rivals[p.rival] || 0) + p.meals; }
  });
  if (hasRole_(me, '報告')) sightings.forEach(s => { A(s.city).seen++; }); // 競合を見たの数も勝江さんだけ（2026-12-17）
  const areas = Object.keys(area).map(k => area[k]).sort((x, y) => y.open - x.open || y.seen - x.seen);

  // 競合を見たは勝江さん（報告）だけに送る（2026-12-17 勝江さんの指示）
  return { me: me.name, all: all, prospects: prospects, sightings: hasRole_(me, '報告') ? sightings : [], areas: areas, at: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'M/d HH:mm') };
}

/** 一度だけ実行：「競合を見た」の競合一覧に「秀勝」を足す（その他の前に） */
function mapSetup() {
  const sh = SpreadsheetApp.openById(RIVAL_BOOK_ID).getSheetByName('競合一覧');
  const v = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]).trim());
  if (v.indexOf('秀勝') >= 0) return '秀勝はもうあります';
  const i = v.indexOf('その他');
  if (i > 0) { sh.insertRowBefore(i + 1); sh.getRange(i + 1, 1).setValue('秀勝'); }
  else sh.appendRow(['秀勝']);
  mapPosCache_();
  return '秀勝を足しました';
}

/** 一回だけ使う：社長の合言葉を「金井」にして、LINEとメールの登録の様子を見る */
function zzKanaiCode() {
  const sh = ss_().getSheetByName(STAFF_SHEET);
  const v = sh.getDataRange().getDisplayValues();
  const used = v.slice(1).filter(r => r[1] === '金井' && String(r[2]).indexOf('社長') < 0);
  if (used.length) { Logger.log('ほかの人が金井を使っている：' + used.map(r => r[0]).join(',')); return; }
  v.forEach((r, i) => {
    if (i && String(r[2]).split(/[・,、\s]+/).indexOf('社長') >= 0) {
      sh.getRange(i + 1, 2).setValue('金井');
      Logger.log('社長の行：' + r[0] + ' 役割=' + r[2] + ' 有効=' + r[5] + ' メール=' + (r[4] ? 'あり' : 'なし') + ' LINE=' + (r[6] ? 'つながっている' : 'まだ'));
    }
  });
}

/* ===================== ミッション（案内・値上げ・指示。取り組みごとの訪問と進み具合）2026-12-04 追加 =====================
 * 値上げは本体価格で決める。税込は開始日の税率で出す（食べ物は8%、2027/04/01〜2029/03/31は1%。10%の品は10%のまま）。
 * 10%の品はデリの商品の名前・略称（「10%」の印）と、食べ物でない品（手数料・洗剤など）で決めた「税率」シートで見る。
 * 決まった値上げは「値上げの結果」に入れ、「値上げ記録」に事務所の表と同じ形（年ごとに 状況・日付・旧価格・新価格・値上額、最後に累計値上額）で足す。
 * 消費税1%の案内や、全社の値上げのように「決まった得意先を全部回る」取り組みを記録して、進み具合を出す。
 * データは「営業 訪問記録（値上げ記録つき）」のスプレッドシートに置く。
 *  ・取り組み：取り組みの名前・結果の選択肢・済みにする結果・対象（全得意先／対象の得意先シート）・使用中
 *  ・対象の得意先：取り組みごとの得意先とメニューごとの今の単価・新しい単価
 *  ・得意先：得意先の一覧（コース・路順・住所・位置・担当）
 *  ・訪問記録：記録（1回の訪問で1行）
 * 新しい値上げを始めるときは「取り組み」に1行足し、「対象の得意先」にその取り組みの得意先と単価を入れて、使用中をTRUEにする。
 */
const ANNAI_ID = 'DRIVE_ID_HIDDEN';
const ANNAI_KIROKU_HEAD = ['記録ID', '訪問日', '目的', '営業担当', '得意先ID', '得意先CD', '得意先名', 'コース', '結果', 'お客様の反応メモ', '次に行く日', '写真', '訪問した場所の緯度経度', '登録日時'];
function annaiSs_() { return SpreadsheetApp.openById(ANNAI_ID); }
function annaiRows_(name) {
  const sh = annaiSs_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).filter(r => r.some(x => x !== '')).map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i]); return o; });
}
function annaiMe_(code) {
  const me = staff_(code);
  if (!me) throw new Error('合言葉が違います');
  const all = eigyoSeeAll_(me);
  if (!all && !hasRole_(me, '営業')) throw new Error('この画面は営業の人だけが使えます');
  return { name: me.name, all: all };
}
function annaiPlans_() {
  return annaiRows_('取り組み').map(r => ({
    name: r['取り組み'], results: String(r['結果の選択肢（・区切り）'] || '').split('・').filter(Boolean),
    done: String(r['済みにする結果（・区切り）'] || '').split('・').filter(Boolean),
    target: r['対象'] || '全得意先', on: String(r['使用中']).toUpperCase() === 'TRUE', memo: r['メモ'] || '',
    priceAt: r['単価を記録する結果'] || '', round: String(r['値上げ記録の回'] || '').trim(), cfg: msnCfg_(r['設定（さわらない）'])
  })).filter(p => p.name);
}
function annaiPlan_(name) {
  const p = annaiPlans_().filter(x => x.name === name)[0];
  if (!p) throw new Error('取り組みが見つかりません：' + name);
  return p;
}
const ANNAI_CACHE_ = {};
function annaiCust_() {
  if (ANNAI_CACHE_.c) return ANNAI_CACHE_.c;
  const list = annaiRows_('得意先').map(r => ({
    id: r['得意先ID'], cd: r['得意先CD'], course: r['コース'], rj: r['路順'], name: r['得意先名'],
    addr: r['住所'], lat: r['緯度'] === '' ? null : Number(r['緯度']), lng: r['経度'] === '' ? null : Number(r['経度']), tanto: r['担当'] || ''
  })).filter(c => c.id);
  // 2026-12-11 勝江さんの指示（何度も言われている）：（夕）のコースは昼のコースに入れる。昼のコースに同じ得意先がいれば1件にまとめる
  const names = {}; list.forEach(c => names[c.course] = 1);
  const lunch = list.filter(c => !/[（(]夕[)）]/.test(c.course)), seen = {};
  lunch.forEach(c => { seen[c.course + '|cd|' + c.cd] = 1; seen[c.course + '|n|' + eigyoNorm_(c.name)] = 1; });
  const out = [];
  list.forEach(c => {
    if (!/[（(]夕[)）]/.test(c.course)) { out.push(c); return; }
    const base = String(c.course).replace(/\s*[（(]夕[)）]\s*/, '');
    if (!names[base]) { out.push(c); return; }
    if ((c.cd && seen[base + '|cd|' + c.cd]) || seen[base + '|n|' + eigyoNorm_(c.name)]) return; // 昼にいる同じ得意先
    out.push(Object.assign({}, c, { course: base, yuu: 1 }));
  });
  return ANNAI_CACHE_.c = out;
}
function annaiTargets_(plan) {
  const all = annaiCust_();
  const w = plan.cfg && plan.cfg.where; // 管理者がアプリで決めた「どこを回る」（2026-12-04）
  if (w && w.kind === 'course') { const ls = w.list.map(x => String(x).replace(/\s*[（(]夕[)）]\s*/, '')); return all.filter(c => ls.indexOf(c.course) >= 0); } // 前に（夕）を選んだミッションも昼のコースで拾う
  if (w && w.kind === 'area') { const m = msnCourseArea_(); return all.filter(c => w.list.indexOf(m[c.course] || 'その他') >= 0); }
  if (plan.target !== '対象の得意先') return all;
  const ids = {};
  annaiRows_('対象の得意先').forEach(r => { if (r['取り組み'] === plan.name) ids[r['得意先ID']] = 1; });
  return all.filter(c => ids[c.id]);
}
/** 取り組みごと・得意先ごとの最新の結果 */
function annaiStatus_(planName) {
  const st = {};
  annaiRows_('訪問記録').forEach(r => { if (r['目的'] === planName && r['得意先ID']) st[r['得意先ID']] = { result: r['結果'], who: r['営業担当'], date: r['訪問日'] }; });
  return st;
}
function annaiTag_(list, plan) {
  const st = annaiStatus_(plan.name);
  return list.map(c => {
    const s = st[c.id];
    return { id: c.id, name: c.name, course: c.course, rj: c.rj, addr: c.addr, tanto: c.tanto,
      status: s ? (plan.done.indexOf(s.result) >= 0 ? '済み' : s.result) : '' };
  });
}
function annaiInit(code) {
  const me = annaiMe_(code);
  try { annaiApply_(); } catch (e) {}  // 開始日が来た値上げを、だれかがこの画面を開いたときに単価表へ反映する
  const plans = annaiPlans_().filter(p => (p.on || me.all) && (me.all || !p.cfg || !p.cfg.who || !p.cfg.who.length || p.cfg.who.indexOf(me.name) >= 0) && (me.all || !p.cfg || !p.cfg.start || p.cfg.start <= annaiToday_()));
  const cur = (plans.filter(p => p.on)[0] || plans[0] || {}).name || '';
  const cnt = {};
  annaiCust_().forEach(c => cnt[c.course] = (cnt[c.course] || 0) + 1);
  const out = { me: me, plans: plans, current: cur, courses: Object.keys(cnt).map(k => ({ course: k, count: cnt[k] })) };
  out.areas = msnAreas_(); // 営業所→コースの順で見せるため、だれにでも返す（2026-12-11）
  if (me.all) { out.sales = roleHolders_('営業').map(s => s.name).filter((n, i, a) => a.indexOf(n) === i); } // ミッションを作る画面用（管理者だけ）
  return out;
}
function annaiList(code, planName, kind, a, b) {
  annaiMe_(code);
  const plan = annaiPlan_(planName);
  let list = annaiTargets_(plan);
  if (kind === 'course') list = list.filter(c => c.course === a);
  else if (kind === 'find') {
    const q = eigyoNorm_(a);
    list = list.filter(c => eigyoNorm_(c.name).indexOf(q) >= 0 || eigyoNorm_(c.addr).indexOf(q) >= 0 || String(c.cd) === String(a).trim()).slice(0, 50);
  } else if (kind === 'near') {
    const lat = Number(a), lng = Number(b), R = 6371000, rad = Math.PI / 180;
    list = list.filter(c => c.lat != null && !isNaN(c.lat)).map(c => {
      const dl = (c.lat - lat) * rad, dn = (c.lng - lng) * rad;
      const h = Math.sin(dl / 2) ** 2 + Math.cos(lat * rad) * Math.cos(c.lat * rad) * Math.sin(dn / 2) ** 2;
      return Object.assign({}, c, { dist: Math.round(2 * R * Math.asin(Math.sqrt(h))) });
    }).sort((x, y) => x.dist - y.dist).slice(0, 15);
    const tagged = annaiTag_(list, plan);
    tagged.forEach((t, i) => t.dist = list[i].dist);
    return tagged;
  } else if (kind === 'yet') {
    const st = annaiStatus_(plan.name);
    list = list.filter(c => !st[c.id] || plan.done.indexOf(st[c.id].result) < 0).slice(0, 300);
  }
  return annaiTag_(list, plan);
}
function annaiCust(code, planName, id) {
  annaiMe_(code);
  const c = annaiCust_().filter(x => x.id === id)[0];
  if (!c) throw new Error('得意先が見つかりません');
  const prices = annaiPrices_(id, planName);
  const visits = annaiRows_('訪問記録').filter(r => r['得意先ID'] === id).map(r => ({
    date: String(r['訪問日']).slice(0, 10), plan: r['目的'], result: r['結果'], who: r['営業担当'], memo: r['お客様の反応メモ'], next: r['次に行く日']
  })).reverse();
  return { cust: c, prices: prices, visits: visits };
}
/** 税率（メニューCD → 8 か 10）。「税率」シートが無いときは全部8 */
function annaiZei_() {
  if (ANNAI_CACHE_.z) return ANNAI_CACHE_.z;
  const z = {};
  annaiRows_('税率').forEach(r => { if (r['メニューCD']) z[String(r['メニューCD']).trim()] = Number(r['税率']) === 10 ? 10 : 8; });
  return ANNAI_CACHE_.z = z;
}
/** その日の税率（0.10・0.08・0.01）。zei は 8 か 10 */
function annaiRateAt_(zei, date) {
  if (Number(zei) === 10) return 0.10;
  const d = String(date || '').replace(/-/g, '/');
  return (d >= '2027/04/01' && d <= '2029/03/31') ? 0.01 : 0.08;
}
function annaiInc_(base, zei, date) { return Math.floor(Number(base) * (1 + annaiRateAt_(zei, date)) + 1e-9); }
function annaiToday_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'); }
/** 得意先の今の単価（メニューごと・内税外税・税率）に、取り組みで決めた新しい本体価格を重ねる */
function annaiPrices_(id, planName) {
  const plan = {};
  annaiRows_('対象の得意先').forEach(r => { if (r['取り組み'] === planName && r['得意先ID'] === id) plan[r['メニュー']] = r; });
  const done = {};
  annaiRows_('値上げの結果').forEach(r => { if (r['取り組み'] === planName && r['得意先ID'] === id) done[r['メニュー']] = r; });
  const zt = annaiZei_(), today = annaiToday_();
  const list = annaiRows_('今の単価').filter(r => r['得意先ID'] === id).map(r => {
    const p = plan[r['メニュー']] || {}, d = done[r['メニュー']];
    const zei = r['税率'] ? Number(r['税率']) : (zt[String(r['メニューCD'])] || 8);
    const base = r['本体価格'] !== '' ? Number(r['本体価格']) : null;
    return { cd: r['メニューCD'], menu: r['メニュー'], tax: r['税'] === '外' ? '外税' : '内税', zei: zei, now: r['今の単価'], base: base,
      inc: r['税込'] || r['税込(8%)'] || (base != null ? annaiInc_(base, zei, today) : ''),
      next: d ? d['新しい本体'] : '', memo: p['メモ'] || '', agreed: d ? (d['開始日'] + ' から（' + d['状態'] + '）') : '' };
  });
  return list;
}
const ANNAI_KEKKA_HEAD = ['記録ID', '取り組み', '得意先ID', '得意先CD', '得意先名', 'コース', 'メニューCD', 'メニュー', '税', '税率', '今の本体', '新しい本体', '値上げ額（本体）', '開始日の税込', '開始日', '営業担当', '決まった日', '状態', '単価表に反映した日'];
function annaiSave(code, rec) {
  const me = annaiMe_(code);
  const plan = annaiPlan_(rec.plan);
  if (plan.results.indexOf(rec.result) < 0) throw new Error('結果を選んでください');
  const c = annaiCust_().filter(x => x.id === rec.id)[0];
  if (!c) throw new Error('得意先が見つかりません');
  if (plan.priceAt && rec.result === plan.priceAt) {
    rec.prices = (rec.prices || []).filter(p => String(p.next).trim() !== '');
    if (!rec.prices.length) throw new Error('決まった本体価格を入れてください');
    if (rec.prices.some(p => isNaN(Number(p.next)) || Number(p.next) <= 0)) throw new Error('決まった本体価格は数字で入れてください');
    if (!rec.start) throw new Error('新しい単価にする日（開始日）を入れてください');
  }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = annaiSs_();
    let sh = ss.getSheetByName('訪問記録');
    if (!sh) { sh = ss.insertSheet('訪問記録'); sh.appendRow(ANNAI_KIROKU_HEAD); }
    const now = new Date(), id = 'H' + Utilities.formatDate(now, 'Asia/Tokyo', 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    let photos = '';
    if (rec.photos && rec.photos.length) {
      const f = annaiPhotoFolder_();
      photos = rec.photos.slice(0, 4).map((p, i) => f.createFile(Utilities.newBlob(Utilities.base64Decode(p.data), p.type || 'image/jpeg', id + '_' + (i + 1) + '.jpg')).getUrl()).join('\n');
    }
    sh.appendRow([id, rec.date ? rec.date.replace(/-/g, '/') : Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd'), plan.name, me.name, c.id, c.cd, c.name, c.course,
      rec.result, rec.memo || '', rec.next ? rec.next.replace(/-/g, '/') : '', photos, rec.lat ? rec.lat + ',' + rec.lng : '', now]);
    if (Number(rec.plus)) { const kh = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]; let pc = kh.indexOf('増えた食数') + 1; if (!pc) { pc = kh.length + 1; sh.getRange(1, pc).setValue('増えた食数').setFontWeight('bold'); } sh.getRange(sh.getLastRow(), pc).setValue(Number(rec.plus)); }
    if (plan.priceAt && rec.result === plan.priceAt && rec.prices && rec.prices.length) {
      let ks = ss.getSheetByName('値上げの結果');
      if (!ks) { ks = ss.insertSheet('値上げの結果'); ks.appendRow(ANNAI_KEKKA_HEAD); ks.setFrozenRows(1); }
      const today = annaiToday_(), start = String(rec.start).replace(/-/g, '/');
      const cur = {};
      annaiRows_('今の単価').filter(r => r['得意先ID'] === c.id).forEach(r => cur[r['メニュー']] = r);
      const zt = annaiZei_();
      rec.prices.forEach(p => {
        const r = cur[p.menu] || {};
        const zei = r['税率'] ? Number(r['税率']) : (zt[String(r['メニューCD'] || p.cd)] || 8);
        const tax = r['税'] || (p.tax === '外税' ? '外' : '内');
        const oldBase = r['本体価格'] !== undefined && r['本体価格'] !== '' ? Number(r['本体価格']) : Number(p.base);
        const nb = Number(p.next);
        ks.appendRow([id, plan.name, c.id, c.cd, c.name, c.course, r['メニューCD'] || p.cd || '', p.menu, tax, zei + '%', oldBase, nb, nb - oldBase,
          annaiInc_(nb, zei, start), start, me.name, today, '反映待ち', '']);
        annaiHist_(ss, { round: plan.round, id: c.id, cd: c.cd, name: c.name, course: c.course, tanto: c.tanto, menu: p.menu, tax: tax, zei: zei,
          oldBase: oldBase, newBase: nb, nowPrice: r['今の単価'], start: start, state: start <= today ? '値上げ済' : '値上げ決定' });
      });
    }
  } finally { lock.releaseLock(); }
  try { annaiApply_(); } catch (e) {}
  return { name: c.name };
}
function annaiPhotoFolder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('ANNAI_PHOTO_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = meishiFolder_().getParents().hasNext() ? meishiFolder_().getParents().next().createFolder('案内・値上げの写真') : DriveApp.createFolder('案内・値上げの写真');
  p.setProperty('ANNAI_PHOTO_FOLDER', f.getId());
  return f;
}
function annaiMine(code, planName) {
  const me = annaiMe_(code);
  return annaiRows_('訪問記録').filter(r => (!planName || r['目的'] === planName) && (me.all || r['営業担当'] === me.name)).slice(-80).reverse().map(r => ({
    id: r['得意先ID'], name: r['得意先名'], date: String(r['訪問日']).slice(0, 10), plan: r['目的'], result: r['結果'], who: r['営業担当'], memo: r['お客様の反応メモ'], next: r['次に行く日']
  }));
}
function annaiProg(code, planName) {
  const me = annaiMe_(code);
  const plan = annaiPlan_(planName);
  const list = annaiTag_(annaiTargets_(plan), plan);
  const recs = annaiRows_('訪問記録').filter(r => r['目的'] === plan.name);
  const people = {};
  recs.forEach(r => {
    const p = people[r['営業担当']] = people[r['営業担当']] || { who: r['営業担当'], visits: 0, custs: {}, results: {} };
    p.visits++; p.custs[r['得意先ID']] = 1; p.results[r['結果']] = (p.results[r['結果']] || 0) + 1;
  });
  const courses = {}, order = [];
  list.forEach(c => {
    if (!courses[c.course]) { courses[c.course] = { course: c.course, total: 0, done: 0, rest: [] }; order.push(c.course); }
    const x = courses[c.course]; x.total++;
    if (c.status === '済み') x.done++; else x.rest.push({ id: c.id, name: c.name, rj: c.rj, status: c.status });
  });
  const done = list.filter(c => c.status === '済み').length;
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const kekka = annaiRows_('値上げの結果').filter(r => r['取り組み'] === plan.name);
  const raise = plan.priceAt ? { rows: kekka.length, custs: Object.keys(kekka.reduce((o, r) => (o[r['得意先ID']] = 1, o), {})).length,
    wait: kekka.filter(r => r['状態'] === '反映待ち').length, done: kekka.filter(r => r['状態'] === '反映済み').length,
    list: kekka.slice(-200).reverse().map(r => ({ name: r['得意先名'], menu: r['メニュー'], tax: r['税'] === '外' ? '外税' : '内税', zei: r['税率'], now: r['今の本体'], next: r['新しい本体'], inc: r['開始日の税込'], start: r['開始日'], state: r['状態'] })) } : null;
  return {
    raise: raise,
    plan: plan.name, total: list.length, done: done, todayVisits: recs.filter(r => String(r['訪問日']).slice(0, 10) === today).length,
    people: Object.keys(people).map(k => ({ who: k, visits: people[k].visits, custs: Object.keys(people[k].custs).length, results: people[k].results })),
    courses: order.map(k => courses[k]), all: me.all
  };
}
/** 決まった新しい単価を、開始日が来たものから「今の単価」の表に反映する（進み具合の画面のボタン、またはこの画面を開いたとき） */
function annaiApply(code) {
  const me = annaiMe_(code); if (!me.all) throw new Error('反映できるのは営業責任者・部長・社長だけです');
  return annaiApply_();
}
function annaiApply_() {
  const ss = annaiSs_(), ks = ss.getSheetByName('値上げの結果'), ps = ss.getSheetByName('今の単価');
  if (!ks || !ps || ks.getLastRow() < 2) return { applied: 0, wait: 0 };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const kv = ks.getDataRange().getDisplayValues(), kh = kv[0], K = n => kh.indexOf(n);
    if (K('新しい本体') < 0) return { applied: 0, wait: 0 };
    const pv = ps.getDataRange().getDisplayValues(), ph = pv[0], P = n => ph.indexOf(n);
    const incCol = P('税込') >= 0 ? P('税込') : P('税込(8%)');
    const today = annaiToday_(), cust = annaiCust_(), plans = annaiPlans_();
    let applied = 0, wait = 0;
    for (let i = 1; i < kv.length; i++) {
      const r = kv[i];
      if (r[K('状態')] !== '反映待ち') continue;
      const start = r[K('開始日')];
      if (start > today) { wait++; continue; }
      const j = pv.findIndex((x, n) => n > 0 && x[P('得意先ID')] === r[K('得意先ID')] && x[P('メニュー')] === r[K('メニュー')]);
      const nb = Number(r[K('新しい本体')]), zei = parseInt(r[K('税率')], 10) || 8, tax = r[K('税')];
      const inc = annaiInc_(nb, zei, start);
      let nowPrice = '';
      if (j > 0) {
        nowPrice = pv[j][P('今の単価')];
        ps.getRange(j + 1, P('前の単価') + 1).setValue(nowPrice);
        ps.getRange(j + 1, P('今の単価') + 1).setValue(tax === '外' ? nb : inc);
        ps.getRange(j + 1, P('本体価格') + 1).setValue(nb);
        if (incCol >= 0) ps.getRange(j + 1, incCol + 1).setValue(inc);
        ps.getRange(j + 1, P('変えた日') + 1).setValue(start);
      }
      const c = cust.filter(x => x.id === r[K('得意先ID')])[0] || {};
      const pl = plans.filter(q => q.name === r[K('取り組み')])[0] || {};
      annaiHist_(ss, { round: pl.round || '', id: r[K('得意先ID')], cd: r[K('得意先CD')], name: r[K('得意先名')], course: r[K('コース')], tanto: c.tanto || '', menu: r[K('メニュー')],
        tax: tax, zei: zei, oldBase: Number(r[K('今の本体')]), newBase: nb, nowPrice: nowPrice, start: start, state: '値上げ済' });
      ks.getRange(i + 1, K('状態') + 1).setValue(j > 0 ? '反映済み' : '反映済み（単価表に無いメニュー）');
      ks.getRange(i + 1, K('単価表に反映した日') + 1).setValue(today);
      applied++;
    }
    return { applied: applied, wait: wait };
  } finally { lock.releaseLock(); }
}
/** 値上げ記録（事務所の表と同じ形）に1回分を書く。
 *  回ごとに「〇〇_状況・日付・旧価格・新価格・値上額」。〇〇は取り組みの「値上げ記録の回」（例 2026年）、空なら開始日の年。同じ回に別の日の値上げ済があれば「〇〇2回目_」の列を足す。最後の累計値上額は全部の値上額の合計。
 *  旧価格・新価格は今までと同じ入れ方：内税の得意先は税込、外税の得意先は本体。税込は開始日の税率で出す（旧も新も同じ税率で出すので、値上額は値上げの分だけになる）。 */
function annaiMenuKey_(m) { m = String(m || '').trim(); return ({ '華弁当': '華セット', '華弁当大': '華セット大盛' })[m] || m; }
function annaiHist_(ss, x) {
  const sh = ss.getSheetByName('値上げ記録');
  if (!sh) return;
  let v = sh.getDataRange().getDisplayValues(), h = v[0];
  const H = n => h.indexOf(n);
  const ymd = String(x.start).replace(/\//g, '-'), base = x.round || (ymd.slice(0, 4) + '年');
  let row = v.findIndex((r, n) => n > 0 && r[H('得意先ID')] === x.id && annaiMenuKey_(r[H('メニュー')]) === annaiMenuKey_(x.menu));
  // どの回の列に入れるか
  let pre = base + '_';
  for (let k = 2; row > 0 && k < 6; k++) {
    const si = H(pre + '状況');
    if (si < 0) break;
    const st = v[row][si], dt = v[row][H(pre + '日付')];
    if (!/^値上げ済/.test(st) || dt === ymd) break;   // 空・未定・決定なら同じ列に入れる。違う日の値上げ済があれば次の回の列へ
    pre = base + k + '回目_';
  }
  if (H(pre + '状況') < 0) {
    const at = H('累計値上額') >= 0 ? H('累計値上額') + 1 : h.length + 1;
    sh.insertColumnsBefore(at, 5);
    sh.getRange(1, at, 1, 5).setValues([[pre + '状況', pre + '日付', pre + '旧価格', pre + '新価格', pre + '値上額']]);
    v = sh.getDataRange().getDisplayValues(); h = v[0];
  }
  if (row < 0) {
    const nr = new Array(h.length).fill('');
    nr[H('得意先ID')] = x.id; nr[H('得意先CD')] = x.cd; if (H('納入先CD') >= 0) nr[H('納入先CD')] = String(x.id).split('-')[1] || '';
    nr[H('得意先名')] = x.name; if (H('今のコース') >= 0) nr[H('今のコース')] = x.course; if (H('担当') >= 0) nr[H('担当')] = x.tanto;
    nr[H('メニュー')] = x.menu; nr[H('税')] = x.tax;
    sh.appendRow(nr);
    v = sh.getDataRange().getDisplayValues(); row = v.length - 1;
  }
  const rate = annaiRateAt_(x.zei, ymd), rateNow = annaiRateAt_(x.zei, annaiToday_());
  let oldP, newP;
  if (x.tax === '外') { oldP = x.oldBase; newP = x.newBase; }
  else {
    oldP = (rate === rateNow && x.nowPrice !== '' && x.nowPrice != null && !isNaN(Number(x.nowPrice))) ? Number(x.nowPrice) : annaiInc_(x.oldBase, x.zei, ymd);
    newP = annaiInc_(x.newBase, x.zei, ymd);
  }
  const prev = v[row][H(pre + '状況')];
  if (x.state === '値上げ済' && /^値上げ済/.test(prev) && v[row][H(pre + '日付')] === ymd) return; // もう入っている
  if (x.state === '値上げ済' && prev === '値上げ決定') { const o = Number(v[row][H(pre + '旧価格')]); if (!isNaN(o) && o > 0) oldP = o; }
  const R = row + 1;
  sh.getRange(R, H(pre + '状況') + 1, 1, 5).setValues([[x.state, ymd, oldP, newP, newP - oldP]]);
  if (x.state === '値上げ済' && H('今の単価(税込)') >= 0) sh.getRange(R, H('今の単価(税込)') + 1).setValue(x.tax === '外' ? annaiInc_(x.newBase, x.zei, ymd) : newP);
  // 累計値上額（値上げ済の回だけ足す。決定だけの回は足さない）
  const rv = sh.getRange(R, 1, 1, h.length).getDisplayValues()[0];
  let sum = 0;
  h.forEach((k, i) => { if (/_値上額$/.test(k)) { const st = rv[H(k.replace(/値上額$/, '状況'))]; const n = Number(String(rv[i]).replace(/,/g, '')); if (!isNaN(n) && st !== '値上げ決定') sum += n; } });
  if (H('累計値上額') >= 0) sh.getRange(R, H('累計値上額') + 1).setValue(sum);
}
/** 一回だけ：税率の表を入れて、今の単価に税率の列を足し、本体・税込を税率で出し直す。値上げの結果の見出しを本体の形にする（2026-12-04） */
function annaiSetup3() {
  const ss = annaiSs_();
  const v = SpreadsheetApp.openById('DRIVE_ID_HIDDEN').getSheets()[0].getDataRange().getDisplayValues();
  let zs = ss.getSheetByName('税率');
  if (zs) zs.clearContents(); else zs = ss.insertSheet('税率');
  zs.getRange(1, 1, v.length, v[0].length).setNumberFormat('@').setValues(v); zs.setFrozenRows(1);
  delete ANNAI_CACHE_.z;
  const zt = annaiZei_();
  const ps = ss.getSheetByName('今の単価');
  let h = ps.getRange(1, 1, 1, ps.getLastColumn()).getDisplayValues()[0];
  if (h.indexOf('税率') < 0) { ps.insertColumnAfter(h.indexOf('税') + 1); ps.getRange(1, h.indexOf('税') + 2).setValue('税率'); }
  h = ps.getRange(1, 1, 1, ps.getLastColumn()).getDisplayValues()[0];
  if (h.indexOf('税込(8%)') >= 0) ps.getRange(1, h.indexOf('税込(8%)') + 1).setValue('税込');
  const pv = ps.getDataRange().getDisplayValues(); h = pv[0];
  const P = n => h.indexOf(n), today = annaiToday_();
  const out = pv.slice(1).map(r => {
    const zei = zt[String(r[P('メニューCD')]).trim()] || 8, rt = annaiRateAt_(zei, today), now = Number(r[P('今の単価')]);
    let base = r[P('本体価格')], inc = r[P('税込')];
    if (!isNaN(now) && r[P('今の単価')] !== '') {
      if (r[P('税')] === '外') { base = now; inc = Math.floor(now * (1 + rt) + 1e-9); }
      else { inc = now; base = Math.round(now / (1 + rt)); }
    }
    return [zei, base, inc];
  });
  if (out.length) {
    ps.getRange(2, P('税率') + 1, out.length, 1).setValues(out.map(o => [o[0]]));
    ps.getRange(2, P('本体価格') + 1, out.length, 1).setValues(out.map(o => [o[1]]));
    ps.getRange(2, P('税込') + 1, out.length, 1).setValues(out.map(o => [o[2]]));
  }
  const ks = ss.getSheetByName('値上げの結果');
  if (ks && ks.getLastRow() <= 1) { ks.clearContents(); ks.getRange(1, 1, 1, ANNAI_KEKKA_HEAD.length).setValues([ANNAI_KEKKA_HEAD]); }
  const p = ss.getSheetByName('取り組み');
  if (p.getRange(1, 8).getDisplayValue() !== '値上げ記録の回') p.getRange(1, 8).setValue('値上げ記録の回');
  const names = p.getRange(2, 1, Math.max(1, p.getLastRow() - 1), 1).getDisplayValues().map(r => r[0]);
  if (names.indexOf('指示（見本）') < 0) p.appendRow(['指示（見本）', '済んだ・まだ・不在・もう一度行く', '済んだ', '全得意先', 'FALSE', '社長・部長からの指示を回るときは、名前を変えて使用中をTRUEにする', '']);
  Logger.log('税率 ' + (v.length - 1) + '件。今の単価 ' + out.length + '行に税率を入れました。10%の行 ' + out.filter(o => o[0] === 10).length);
}
/** 一回だけ：今の単価の表と、値上げの結果の表を作る（2026-12-04） */
function annaiSetup2() {
  const ss = annaiSs_();
  const v = SpreadsheetApp.openById('DRIVE_ID_HIDDEN').getSheets()[0].getDataRange().getDisplayValues();
  let sh = ss.getSheetByName('今の単価');
  if (sh) sh.clearContents(); else sh = ss.insertSheet('今の単価');
  sh.getRange(1, 1, v.length, v[0].length).setNumberFormat('@').setValues(v); sh.setFrozenRows(1);
  let ks = ss.getSheetByName('値上げの結果');
  if (!ks) { ks = ss.insertSheet('値上げの結果'); ks.appendRow(ANNAI_KEKKA_HEAD); ks.setFrozenRows(1); }
  const p = ss.getSheetByName('取り組み');
  p.getRange(1, 7).setValue('単価を記録する結果');
  const pv = p.getDataRange().getValues();
  for (let i = 1; i < pv.length; i++) if (String(pv[i][0]).indexOf('値上げ') === 0) { p.getRange(i + 1, 4).setValue('全得意先'); p.getRange(i + 1, 7).setValue('了承'); }
  Logger.log('今の単価 ' + (v.length - 1) + '行。値上げの結果の表を用意しました');
}
/** 一回だけ：取り込み用のシートから「得意先」「対象の得意先」「取り組み」を作る（エディタから実行） */
function annaiSetup() {
  const ss = annaiSs_();
  const copy = (srcId, name) => {
    const v = SpreadsheetApp.openById(srcId).getSheets()[0].getDataRange().getDisplayValues();
    let sh = ss.getSheetByName(name);
    if (sh) { sh.clearContents(); } else { sh = ss.insertSheet(name); }
    sh.getRange(1, 1, v.length, v[0].length).setNumberFormat('@').setValues(v);
    sh.setFrozenRows(1);
    return v.length - 1;
  };
  const old = ss.getSheetByName('得意先');
  if (old && !ss.getSheetByName('得意先_前の版_20261204')) old.copyTo(ss).setName('得意先_前の版_20261204');
  const n1 = copy('DRIVE_ID_HIDDEN', '得意先');
  const n2 = copy('DRIVE_ID_HIDDEN', '対象の得意先');
  let p = ss.getSheetByName('取り組み');
  if (!p) {
    p = ss.insertSheet('取り組み');
    p.getRange(1, 1, 3, 6).setValues([
      ['取り組み', '結果の選択肢（・区切り）', '済みにする結果（・区切り）', '対象', '使用中', 'メモ'],
      ['消費税1%の案内', '案内を渡して説明した・案内だけ置いてきた・不在・もう一度行く', '案内を渡して説明した・案内だけ置いてきた', '対象の得意先', 'TRUE', '全得意先（加工）。単価は今の税込8%→1%税込'],
      ['値上げ（見本）', '了承・保留・断られた・不在・もう一度行く', '了承・断られた', '対象の得意先', 'FALSE', '値上げを始めるときは、名前を変えて「対象の得意先」に得意先と新しい単価を入れ、使用中をTRUEにする']
    ]);
    p.setFrozenRows(1);
  }
  Logger.log('得意先 ' + n1 + '件、対象の得意先 ' + n2 + '行、取り組み ' + (p.getLastRow() - 1) + '件');
}

/* ===================== 社長の営業日報フォームの取り込み・見込み客の一覧（2026-12-04 追加） =====================
 * 社長のフォーム「花梨ー営業日報・他社状況（回答）」の記録を、新規営業の「営業先リスト」「営業記録」に取り込む（フォームの表は見るだけ）。
 * 同じ客先（会社名の書き方の違いを除いて同じ）は1社にまとめる。給食会社→今の弁当業者、食数→今の食数、単価→今の単価、コメント→話した内容、報告者→営業担当。
 * ランクは試作「【試作】営業の見込み客リスト（A〜Dランク）」の仮ランクを入れる。取り込んだ記録は「フォームの受付」に印を残し、2回入らないようにする。
 * フォームと両方で動かす間は、新しいフォームの記録を、だれかが新規営業を開いたときに足していく。
 */
const NIPPO_FORM_ID = 'DRIVE_ID_HIDDEN';   // 花梨ー営業日報・他社状況（回答）
const NIPPO_RANK_ID = 'DRIVE_ID_HIDDEN';   // 【試作】営業の見込み客リスト（A〜Dランク）
const MIKOMI_OPTS = ['A（2か月以内に決まりそう）', 'B（話は聞いてくれる）', 'C（まだわからない）', 'D（今は無理）'];
const MIKOMI_GOAL = 40; // Aの見込み食数の目標（月）
function mikomiLabel_(s) {
  const c = String(s || '').normalize('NFKC').trim().charAt(0).toUpperCase();
  return MIKOMI_OPTS.filter(o => o.charAt(0) === c)[0] || '';
}
/** 報告者（名字）→ 担当者シートの名前 */
function nippoStaffMap_() {
  const sh = ss_().getSheetByName('担当者');
  const names = sh ? sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getDisplayValues().map(r => r[0]).filter(Boolean) : [];
  return s => {
    s = String(s || '').trim();
    const k = s.replace(/\s/g, '');
    return names.filter(n => n.replace(/\s/g, '').indexOf(k) === 0 && !/テスト/.test(n))[0] || s;
  };
}
/** フォームの回答（見るだけ） */
function nippoFormRows_() {
  const book = SpreadsheetApp.openById(NIPPO_FORM_ID);
  const sh = book.getSheets().filter(s => s.getLastRow() > 0 && s.getRange(1, 1, 1, s.getLastColumn()).getDisplayValues()[0].indexOf('客先名') >= 0)[0];
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).map(r => { const o = {}; h.forEach((k, i) => o[String(k).trim()] = String(r[i] || '').trim()); return o; })
    .filter(o => o['タイムスタンプ'] && o['客先名']);
}
/** 試作の表の仮ランク（会社名ごと） */
function nippoRanks_() {
  const m = {};
  try {
    const sh = SpreadsheetApp.openById(NIPPO_RANK_ID).getSheetByName('見込み客リスト');
    const v = sh.getDataRange().getDisplayValues(), h = v[0], H = n => h.indexOf(n);
    v.slice(1).forEach(r => { const k = eigyoNorm_(r[H('客先名')]); if (k && !m[k]) m[k] = { rank: r[H('ランク')], addr: r[H('住所')] }; });
  } catch (e) {}
  return m;
}
/** 「03-10」と受け付けた日時から、訪問日（年つき）を出す */
function nippoVisitDay_(md, ts) {
  const t = String(ts).match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  if (!t) return '';
  const y = Number(t[1]), tm = Number(t[2]);
  const m = String(md || '').normalize('NFKC').match(/(\d{1,2})\D+(\d{1,2})/);
  if (!m) return t[1] + '/' + ('0' + t[2]).slice(-2) + '/' + ('0' + t[3]).slice(-2);
  const mm = Number(m[1]), dd = Number(m[2]);
  const yy = mm > tm + 1 ? y - 1 : y; // 年をまたいで後から出したもの
  return yy + '/' + ('0' + mm).slice(-2) + '/' + ('0' + dd).slice(-2);
}
/** 取り込み本体。opt = { dry:true（下見だけ）, keepApp:true（アプリにある会社はアプリのランクのまま）, oldMap:{A:'A',B:'B',C:'C'}（今のアプリのA〜Cを新しい4段階へ） } */
function nippoImport_(opt) {
  opt = opt || {};
  const form = nippoFormRows_();
  const sh = eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD);
  const kh = eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD.concat(['フォームの受付']));
  const comps = eigyoRows_(sh), recs = eigyoRows_(kh);
  const done = {};
  recs.forEach(r => { String(r['フォームの受付'] || '').split('\n').forEach(k => { if (k) done[k] = 1; }); });
  const key = f => f['タイムスタンプ'] + '|' + f['報告者'] + '|' + f['客先名'];
  const who = nippoStaffMap_(), ranks = nippoRanks_();
  // アプリに同じ訪問の記録がもうあるフォームの行は、新しく作らずにその記録へ結びつける（先に入れた方を残す）
  const appFree = recs.filter(r => r['記録ID'] && r['記録方法'] !== 'フォーム' && !r['フォームの受付']), attach = [];
  const todo = form.filter(f => !done[key(f)]).filter(f => {
    const w = who(f['報告者']), d = nippoVisitDay_(f['訪問日'], f['タイムスタンプ']);
    const i = appFree.findIndex(r => r['営業担当'] === w && nippoDay_10_(r['訪問日']) === d && nippoSame_(r['会社名'], f['客先名']));
    if (i < 0) { // もう結びつけた記録に、同じ訪問がフォームからもう一度来たとき（アプリから送ったあと本人も入れた）は、同じ記録に印を足すだけにする
      const j = recs.filter(r => r['記録ID'] && r['記録方法'] !== 'フォーム' && r['フォームの受付'] && r['営業担当'] === w && nippoDay_10_(r['訪問日']) === d && nippoSame_(r['会社名'], f['客先名']))[0];
      if (!j) return true;
      j['フォームの受付'] += '\n' + key(f); attach.push({ row: j._row, key: j['フォームの受付'], name: f['客先名'] }); return false;
    }
    attach.push({ row: appFree[i]._row, key: key(f), name: f['客先名'] }); appFree[i]['フォームの受付'] = key(f); appFree.splice(i, 1); return false;
  });
  const byName = {};
  comps.forEach(c => { const k = eigyoNorm_(c['会社名']); if (k && !/テスト/.test(c['会社名'] + c['営業担当']) && !byName[k]) byName[k] = c; });
  // 客先ごとにまとめる
  const groups = {}, order = [];
  todo.forEach(f => {
    const k = eigyoNorm_(f['客先名']);
    if (!groups[k]) { groups[k] = []; order.push(k); }
    groups[k].push(Object.assign({}, f, { _day: nippoVisitDay_(f['訪問日'], f['タイムスタンプ']), _who: who(f['報告者']) }));
  });
  const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyMMddHHmm');
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const newComps = [], updComps = [], newRecs = [], rankCount = {};
  let seq = 0;
  order.forEach(k => {
    const g = groups[k].sort((a, b) => (a._day + a['タイムスタンプ']) < (b._day + b['タイムスタンプ']) ? -1 : 1);
    const first = g[0], last = g[g.length - 1];
    const rk = ranks[k] || {};
    let id, name;
    const ex = byName[k];
    if (ex) {
      id = ex['営業先ID']; name = ex['会社名'];
      const upd = { _row: ex._row, name: name };
      if (String(last._day) > String(ex['最終訪問日'] || '').replace(/-/g, '/')) upd['最終訪問日'] = last._day;
      if (!ex['住所'] && (rk.addr || last['住所'])) upd['住所'] = rk.addr || last['住所'];
      const appRank = ex['見込み'] ? (opt.oldMap && opt.oldMap[ex['見込み'].charAt(0)] ? mikomiLabel_(opt.oldMap[ex['見込み'].charAt(0)]) : mikomiLabel_(ex['見込み'])) : '';
      const formRank = mikomiLabel_(rk.rank);
      const r = (opt.keepApp !== false && appRank) ? appRank : (formRank || appRank);
      if (r && r !== ex['見込み']) upd['見込み'] = r;
      if (/取引/.test(rk.rank || '') && ex['状態'] !== '契約済み' && opt.keepApp === false) upd['状態'] = '契約済み';
      updComps.push(upd);
      rankCount[(upd['見込み'] || ex['見込み'] || '').charAt(0) || (ex['状態'] === '契約済み' ? '契約済み' : '未設定')] = (rankCount[(upd['見込み'] || ex['見込み'] || '').charAt(0) || (ex['状態'] === '契約済み' ? '契約済み' : '未設定')] || 0) + 1;
    } else {
      id = 'EF' + stamp + ('000' + (++seq)).slice(-4); name = last['客先名'];
      const rank = mikomiLabel_(rk.rank);
      const won = /取引/.test(rk.rank || '');
      const o = {
        '営業先ID': id, '登録日': first._day, '最終訪問日': last._day, '営業担当': last._who, '会社名': name,
        '住所': rk.addr || last['住所'], '状態': won ? '契約済み' : '訪問済み', '見込み': won ? '' : rank,
        'メモ': '社長の営業日報フォームから取り込み（' + today + '）' + (rk.rank === '取引中' ? '。取引中（今の業者が花梨）' : rk.rank === '取引開始' ? '。取引開始' : '')
      };
      newComps.push(o);
      const c = won ? '契約済み' : (rank.charAt(0) || '未設定');
      rankCount[c] = (rankCount[c] || 0) + 1;
    }
    g.forEach(f => {
      newRecs.push({
        '記録ID': 'KF' + stamp + ('0000' + (newRecs.length + 1)).slice(-5), '営業先ID': id, '会社名': name, '訪問日': f._day, '営業担当': f._who,
        '話した内容': f['コメント'], '今の弁当業者': f['給食会社'], '今の食数': f['食数'], '今の単価': f['単価'],
        '登録日時': f['タイムスタンプ'], '記録方法': 'フォーム', 'フォームの受付': key(f)
      });
    });
  });
  const result = {
    attached: attach.map(a => a.name), form: form.length, already: form.length - todo.length - attach.length, records: newRecs.length, companies: order.length,
    newCompanies: newComps.length, merged: updComps.map(u => u.name), ranks: rankCount,
    people: newRecs.reduce((o, r) => (o[r['営業担当']] = (o[r['営業担当']] || 0) + 1, o), {}),
    sample: order.slice(0, 400).filter((k, i) => i % 97 === 3).slice(0, 4).map(k => {
      const c = newComps.filter(x => eigyoNorm_(x['会社名']) === k)[0] || byName[k] || {};
      const rs = newRecs.filter(r => eigyoNorm_(r['会社名']) === k || r['営業先ID'] === c['営業先ID']);
      return { 会社名: c['会社名'], 住所: c['住所'], 営業担当: c['営業担当'], 見込み: c['見込み'], 状態: c['状態'],
        記録: rs.slice(-3).map(r => r['訪問日'] + '　' + r['営業担当'] + '　' + r['今の弁当業者'] + '　' + r['今の食数'] + '食　' + r['今の単価'] + '　' + r['話した内容']) };
    })
  };
  if (opt.dry) return result;
  if (!newRecs.length && !updComps.length && !attach.length) return result;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = ss_();
    if (!opt.noBackup) [EIGYO_SHEET, KIROKU_SHEET].forEach(n => {
      const nm = n + '_控え_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
      if (!ss.getSheetByName(nm)) ss.getSheetByName(n).copyTo(ss).setName(nm);
    });
    const put = (s, list) => {
      if (!list.length) return;
      const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
      Object.keys(list[0]).forEach(k => { if (h.indexOf(k) < 0) { h.push(k); s.getRange(1, h.length).setValue(k).setFontWeight('bold'); } });
      const rows = list.map(o => h.map(k => o[k] === undefined ? '' : o[k]));
      s.getRange(s.getLastRow() + 1, 1, rows.length, h.length).setNumberFormat('@').setValues(rows);
    };
    put(sh, newComps);
    updComps.forEach(u => { const o = Object.assign({}, u); delete o._row; delete o.name; if (Object.keys(o).length) eigyoSet_(sh, u._row, o); });
    attach.forEach(a => eigyoSet_(kh, a.row, { 'フォームの受付': a.key }));
    put(kh, newRecs);
    if (opt.oldMap) nippoOldRank_([sh, kh], opt.oldMap);
    PropertiesService.getScriptProperties().setProperty('NIPPO_IMPORTED', today);
  } finally { lock.releaseLock(); }
  return result;
}
/** 前の3段階（A取れそう・B五分五分・Cむずかしい）を新しい4段階に直す（営業先と記録の両方） */
function nippoOldRank_(sheets, map) {
  const old = { 'A（取れそう）': 'A', 'B（五分五分）': 'B', 'C（むずかしい）': 'C' };
  sheets.forEach(s => {
    const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0], c = h.indexOf('見込み') + 1;
    if (!c || s.getLastRow() < 2) return;
    const rg = s.getRange(2, c, s.getLastRow() - 1, 1), v = rg.getValues();
    let n = 0;
    v.forEach(r => { const k = old[String(r[0]).trim()]; if (k) { r[0] = mikomiLabel_(map[k] || k); n++; } });
    if (n) rg.setValues(v);
  });
}
/** 下見（エディタから実行してログを見る） */
function nippoImportPreview() { const r = nippoImport_({ dry: true }); Logger.log(JSON.stringify(r, null, 1)); return r; }
/** 本番の取り込み（エディタから実行。勝江さんの確認のあと） */
/* 2026-12-04 勝江さん：もうアプリにある12社は本多さんのランクのまま、前のC（むずかしい）はD（今は無理）に */
function nippoImportRun() { const r = nippoImport_({ keepApp: true, oldMap: { A: 'A', B: 'B', C: 'D' } }); Logger.log(JSON.stringify(r, null, 1)); return r; }
/** フォームと両方で動かす間：新しいフォームの記録を足す（新規営業を開いたとき、10分に1回まで） */
function nippoSync_() {
  if (!PropertiesService.getScriptProperties().getProperty('NIPPO_IMPORTED')) return;
  const c = CacheService.getScriptCache();
  if (c.get('nippoSync')) return;
  c.put('nippoSync', '1', 600);
  try { nippoImport_({ keepApp: true, noBackup: true }); } catch (e) {}
}

/** 見込み客の一覧・訪問の一覧（社長のフォームと同じ列の並び）・ランク別の集計。営業は自分の分、責任者・社長は全員分 */
function eigyoReport(code) {
  const me = eigyoMe_(code);
  const all = eigyoSeeAll_(me), test = /テスト/.test(me.name);
  return nippoReportData_(all ? '' : me.name, test);
}
function nippoReportData_(only, test) {
  const comps = eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD)).filter(c => c['営業先ID'] && (test || !/テスト/.test(c['会社名'] + c['営業担当'])) && (!only || c['営業担当'] === only));
  const ids = {}; comps.forEach(c => ids[c['営業先ID']] = c);
  const recs = eigyoRows_(eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD)).filter(r => ids[r['営業先ID']]);
  const day = r => String(r['訪問日'] || '').replace(/-/g, '/').slice(0, 10);
  const sortKey = r => day(r) + ' ' + String(r['登録日時'] || '').replace(/(\D)(\d)(?=:)/, '$10$2'); // 9:05 → 09:05 にそろえて並べる
  recs.sort((a, b) => sortKey(a) < sortKey(b) ? -1 : 1);
  const byId = {};
  recs.forEach(r => (byId[r['営業先ID']] = byId[r['営業先ID']] || []).push(r));
  const pick = (rs, f) => { for (let i = rs.length - 1; i >= 0; i--) if (String(rs[i][f] || '').trim()) return String(rs[i][f]).trim(); return ''; };
  const sur = n => String(n || '').split(/\s/)[0];
  const visits = recs.map(r => {
    const c = ids[r['営業先ID']];
    return [String(r['登録日時'] || ''), day(r), sur(r['営業担当']), r['今の弁当業者'] || '', r['会社名'] || c['会社名'], c['住所'] || '', r['今の食数'] || '', r['今の単価'] || '',
      r['話した内容'] || '', (c['見込み'] || '').charAt(0) || (c['状態'] === '契約済み' ? '契約済み' : ''), r['次にやること'] || '', String(r['次の訪問予定日'] || '').slice(0, 10)];
  });
  const custs = comps.map(c => {
    const rs = byId[c['営業先ID']] || [];
    const meals = mapNum_(pick(rs, '今の食数'));
    return [(c['見込み'] || '').charAt(0) || (c['状態'] === '契約済み' ? '契約済み' : '未設定'), c['会社名'], c['住所'] || '', pick(rs, '今の弁当業者'), meals || pick(rs, '今の食数'), pick(rs, '今の単価'),
      rs.length ? day(rs[rs.length - 1]) : String(c['最終訪問日'] || '').slice(0, 10), rs.length, sur(c['営業担当']), pick(rs, '話した内容'), pick(rs, '次にやること'), String(pick(rs, '次の訪問予定日')).slice(0, 10), c['営業先ID']];
  });
  const sum = {};
  ['A', 'B', 'C', 'D', '未設定', '契約済み'].forEach(k => sum[k] = { n: 0, meals: 0 });
  custs.forEach(r => { const s = sum[r[0]] || (sum[r[0]] = { n: 0, meals: 0 }); s.n++; s.meals += Number(r[4]) || 0; });
  return {
    at: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'), all: !only, goal: MIKOMI_GOAL,
    visitHead: ['タイムスタンプ', '訪問日', '報告者', '給食会社', '客先名', '住所', '食数', '単価', 'コメント', 'ランク', '次にやること', '次の訪問予定日'],
    custHead: ['ランク', '客先名', '住所', '今の業者', '食数', '単価', '最後に行った日', '行った回数', '担当', '最新のコメント', '次にやること', '次の訪問予定日'],
    visits: visits, custs: custs, sum: sum, meanings: MIKOMI_OPTS
  };
}
/** 責任者・社長：見込み客の表をスプレッドシートに出して開く（毎回作り直す）。
 *  「まとめ」（ランク別・人別・月別・週別）、「見込み客一覧」、「訪問の一覧」の3枚。並べ替え・絞り込みは1行目の▼から */
function eigyoReportSheet(code) {
  const me = eigyoMe_(code);
  if (!eigyoSeeAll_(me)) throw new Error('スプレッドシートに出せるのは営業責任者・社長だけです');
  const d = nippoReportData_('', false); // スプレッドシートにはテストの営業先を出さない
  const ord = { A: 1, B: 2, C: 3, D: 4, '未設定': 5, '契約済み': 6 };
  d.custs.sort((a, b) => (ord[a[0]] || 9) - (ord[b[0]] || 9) || (Number(b[4]) || 0) - (Number(a[4]) || 0));
  const p = PropertiesService.getScriptProperties();
  let book = null;
  try { book = SpreadsheetApp.openById(p.getProperty('NIPPO_REPORT_ID')); } catch (e) {}
  if (!book) {
    book = SpreadsheetApp.create('営業の見込み客と訪問の一覧（新規営業アプリから）');
    p.setProperty('NIPPO_REPORT_ID', book.getId());
    try { DriveApp.getFileById(book.getId()).moveTo(meishiFolder_().getParents().next()); } catch (e) {}
    try { DriveApp.getFileById(book.getId()).setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  }
  const GREEN = '#1f6b4f', PALE = '#e6f2ec', LINE = '#cfd8d3';
  const RC = { A: '#fbd5cc', B: '#ffe6c2', C: '#d6e4f7', D: '#e3e3e3', '契約済み': '#cfeccf', '未設定': '#ffffff' };
  const fresh = name => { // 前のシートを消して作り直す（色や幅を毎回きれいにするため）
    const tmp = book.insertSheet('作成中_' + name, book.getSheets().length);
    const old = book.getSheetByName(name);
    if (old) book.deleteSheet(old);
    tmp.setName(name);
    return tmp;
  };
  // ---------- 一覧の2枚 ----------
  const list = (name, head, rows, opt) => {
    const sh = fresh(name), n = rows.length, w = head.length;
    sh.getRange(1, 1, 1, w).setValues([head]).setBackground(GREEN).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(1, 1, 1, w).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP); sh.setRowHeight(1, 36); sh.setFrozenRows(1); if (opt.freezeCols) sh.setFrozenColumns(opt.freezeCols);
    if (n) {
      const rg = sh.getRange(2, 1, n, w);
      rg.setNumberFormat('@');
      (opt.num || []).forEach(c => sh.getRange(2, c, n, 1).setNumberFormat('#,##0'));
      rg.setValues(rows.map(r => r.map((x, i) => (opt.num || []).indexOf(i + 1) >= 0 && x !== '' && !isNaN(Number(x)) ? Number(x) : (x == null ? '' : String(x)))));
      rg.setVerticalAlignment('top').setFontSize(10);
      sh.getRange(1, 1, n + 1, w).setBorder(true, true, true, true, true, true, LINE, SpreadsheetApp.BorderStyle.SOLID);
      try { sh.getRange(1, 1, n + 1, w).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false).setHeaderRowColor(GREEN).setFirstRowColor('#ffffff').setSecondRowColor('#f5f8f6'); } catch (e) {}
      sh.getRange(1, 1, 1, w).setFontColor('#ffffff');
      const rc = opt.rankCol;
      sh.getRange(2, rc, n, 1).setBackgrounds(rows.map(r => [RC[r[rc - 1]] || '#ffffff'])).setFontWeight('bold').setHorizontalAlignment('center');
      (opt.wrap || []).forEach(c => sh.getRange(2, c, n, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP));
      (opt.clip || []).forEach(c => sh.getRange(2, c, n, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP));
      (opt.center || []).forEach(c => sh.getRange(2, c, n, 1).setHorizontalAlignment('center'));
      sh.getRange(1, 1, n + 1, w).createFilter();
    }
    opt.widths.forEach((x, i) => sh.setColumnWidth(i + 1, x));
    if (sh.getMaxColumns() > w) sh.deleteColumns(w + 1, sh.getMaxColumns() - w);
    if (sh.getMaxRows() > n + 30) sh.deleteRows(n + 31, sh.getMaxRows() - n - 30);
    return sh;
  };
  // ---------- まとめ ----------
  const sh = fresh('まとめ');
  sh.setHiddenGridlines(true);
  const W = 10;
  [150, 84, 84, 84, 84, 84, 84, 84, 84, 84].forEach((x, i) => sh.setColumnWidth(i + 1, x));
  if (sh.getMaxColumns() > W) sh.deleteColumns(W + 1, sh.getMaxColumns() - W);
  const ranks = ['A', 'B', 'C', 'D', '未設定', '契約済み'];
  const mean = { A: '2か月以内に決まりそう', B: '話は聞いてくれる', C: 'まだわからない', D: '今は無理', '未設定': 'ランクがまだ', '契約済み': 'もう取れた所' };
  const people = Object.keys(d.custs.concat(d.visits.map(v => { const x = []; x[8] = v[2]; return x; })).reduce((o, r) => { if (r[8]) o[r[8]] = 1; return o; }, {})).sort();
  const weekOf = s => { const m = String(s).match(/^(\d{4})\/(\d{2})\/(\d{2})/); if (!m) return ''; const t = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])); t.setUTCDate(t.getUTCDate() - ((t.getUTCDay() + 6) % 7)); return Utilities.formatDate(t, 'UTC', 'yyyy/MM/dd'); };
  const weekLabel = k => { const t = new Date(k.replace(/\//g, '-') + 'T00:00:00Z'), e = new Date(t.getTime() + 6 * 86400000); return k.slice(0, 4) + '年 ' + (t.getUTCMonth() + 1) + '/' + t.getUTCDate() + '〜' + (e.getUTCMonth() + 1) + '/' + e.getUTCDate(); };
  const first = {};
  d.visits.forEach(r => { if (!first[r[4]] || r[1] < first[r[4]]) first[r[4]] = r[1]; });
  const period = key => {
    const M = {};
    d.visits.forEach(r => { const k = key(r[1]); if (!k) return; const m = M[k] || (M[k] = { n: 0, c: {}, nw: {}, p: {} }); m.n++; m.c[r[4]] = 1; if (key(first[r[4]]) === k) m.nw[r[4]] = 1; m.p[r[2]] = (m.p[r[2]] || 0) + 1; });
    return M;
  };
  const MM = period(s => String(s).slice(0, 7)), WW = period(weekOf);
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const thisM = MM[today.slice(0, 7)] || { n: 0 }, thisW = WW[weekOf(today)] || { n: 0 };
  const aMeals = d.sum.A.meals, inStock = d.sum.A.n + d.sum.B.n + d.sum.C.n + d.sum.D.n;
  // 題
  sh.getRange(1, 1, 1, W).merge().setValue('営業の見込み客 まとめ').setFontSize(18).setFontWeight('bold').setFontColor(GREEN).setVerticalAlignment('middle');
  sh.setRowHeight(1, 40);
  sh.getRange(2, 1, 1, W).merge().setValue(d.at + ' 時点（新規営業アプリから作成）。この表は作り直すたびに上書きされます。書き込みや並べ替えをするときは「ファイル → コピーを作成」で自分用を作ってください。').setFontSize(9).setFontColor('#666666').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.setRowHeight(2, 34);
  // 大きい数字
  const cards = [['Aの見込み食数', aMeals, '食'], ['月の目標', d.goal, '食'], ['見込み客（A〜D）', inStock, '社'], ['今月の訪問', thisM.n, '件'], ['今週の訪問', thisW.n, '件']];
  cards.forEach((c, i) => {
    const col = 1 + i * 2;
    sh.getRange(4, col, 1, 2).merge().setValue(c[0]).setBackground(GREEN).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange(5, col, 1, 2).merge().setValue(c[1]).setNumberFormat('#,##0"' + c[2] + '"').setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setBackground(PALE);
    sh.getRange(4, col, 2, 2).setBorder(true, true, true, true, null, null, '#ffffff', SpreadsheetApp.BorderStyle.SOLID_THICK);
  });
  sh.setRowHeight(5, 44);
  sh.getRange(6, 1, 1, W).merge().setValue(aMeals >= d.goal ? 'Aの見込み食数の合計は、月の目標に届いています。' : 'Aの見込み食数の合計が月の目標に ' + (d.goal - aMeals) + '食 足りません。BをAに上げる・新しい所を足す。').setFontColor(aMeals >= d.goal ? '#2e7d32' : '#b3401f').setFontWeight('bold');
  // 表を1つ書く
  let row = 8;
  const table = (title, head, rows, o) => {
    o = o || {};
    sh.getRange(row, 1, 1, W).merge().setValue(title).setFontSize(12).setFontWeight('bold').setFontColor(GREEN).setBorder(null, null, true, null, null, null, GREEN, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    row++;
    const w = head.length;
    sh.getRange(row, 1, 1, w).setValues([head]).setBackground(PALE).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    if (rows.length) {
      const rg = sh.getRange(row + 1, 1, rows.length, w);
      sh.getRange(row + 1, 1, rows.length, 1).setNumberFormat('@').setFontWeight('bold'); // 先に文字の形にする（「2026年12月」が日付の数字に化けないように）
      sh.getRange(row + 1, 2, rows.length, w - 1).setNumberFormat('#,##0;-#,##0;').setHorizontalAlignment('right');
      rg.setValues(rows);
      if (o.textCols) o.textCols.forEach(c => sh.getRange(row + 1, c, rows.length, 1).setNumberFormat('@').setHorizontalAlignment('left'));
      if (o.rankBg) sh.getRange(row + 1, 1, rows.length, 1).setBackgrounds(rows.map(r => [RC[r[0]] || '#ffffff'])).setHorizontalAlignment('center');
      if (o.total) sh.getRange(row + rows.length, 1, 1, w).setFontWeight('bold').setBackground('#f5f8f6');
    }
    sh.getRange(row, 1, rows.length + 1, w).setBorder(true, true, true, true, true, true, LINE, SpreadsheetApp.BorderStyle.SOLID);
    const at = row;
    row += rows.length + 3;
    return at;
  };
  // ランク別（意味は右の列をつないで見せる）
  const rankAt = table('ランク別', ['ランク', '件数', '見込み食数', '意味', '', '', ''], ranks.map(k => [k, d.sum[k].n, d.sum[k].meals, mean[k], '', '', '']), { rankBg: true, textCols: [4] });
  for (let i = 0; i <= ranks.length; i++) sh.getRange(rankAt + i, 4, 1, 4).merge().setHorizontalAlignment(i ? 'left' : 'center');
  // 人別
  const P = {};
  d.custs.forEach(r => { const x = P[r[8]] || (P[r[8]] = { n: 0, am: 0 }); x[r[0]] = (x[r[0]] || 0) + 1; x.n++; if (r[0] === 'A') x.am += Number(r[4]) || 0; });
  const cp = people.filter(x => P[x]);
  const pRows = cp.map(x => [x, P[x].A || 0, P[x].B || 0, P[x].C || 0, P[x].D || 0, P[x]['契約済み'] || 0, P[x].n, P[x].am]);
  pRows.push(['合計'].concat([1, 2, 3, 4, 5, 6, 7].map(i => pRows.reduce((s, r) => s + r[i], 0))));
  table('人別（担当ごとの見込み客）', ['担当', 'A', 'B', 'C', 'D', '契約済み', '合計', 'Aの食数'], pRows, { total: true });
  // 月別・週別
  const vp = people.filter(x => d.visits.some(v => v[2] === x)).slice(0, 6);
  const pHead = lab => [lab, '訪問', '行った会社', '初めて行った'].concat(vp);
  const pRow = (M, k, lab) => [lab, M[k].n, Object.keys(M[k].c).length, Object.keys(M[k].nw).length].concat(vp.map(x => M[k].p[x] || 0));
  const mKeys = Object.keys(MM).sort().reverse();
  const mRows = mKeys.map(k => pRow(MM, k, k.slice(0, 4) + '年' + Number(k.slice(5)) + '月'));
  mRows.push(['合計', d.visits.length, Object.keys(first).length, ''].concat(vp.map(x => d.visits.filter(v => v[2] === x).length)));
  const monthAt = table('月別（訪問の数。右は担当ごとの訪問）', pHead('月'), mRows, { total: true });
  const wKeys = Object.keys(WW).sort().reverse().slice(0, 12);
  table('週別（月曜〜日曜。新しい12週）', pHead('週'), wKeys.map(k => pRow(WW, k, weekLabel(k))));
  sh.getRange(row, 1, 1, W).merge().setValue('訪問＝記録の数、行った会社＝その期間に行った会社の数、初めて行った＝その期間に初めて記録がある会社の数。見込み食数＝最後に聞いた「今の食数」の合計。').setFontSize(9).setFontColor('#666666').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.setRowHeight(row, 34);
  if (sh.getMaxRows() > row + 2) sh.deleteRows(row + 3, sh.getMaxRows() - row - 2);
  sh.setFrozenRows(2);
  // ---------- 一覧 ----------
  list('見込み客一覧', d.custHead, d.custs.map(r => r.slice(0, 12)), { rankCol: 1, num: [5, 8], freezeCols: 2, wrap: [10, 11], clip: [3], center: [7, 8, 9, 12],
    widths: [78, 200, 220, 110, 68, 80, 124, 100, 68, 380, 200, 124] });
  list('訪問の一覧', d.visitHead, d.visits.slice().reverse(), { rankCol: 10, freezeCols: 0, wrap: [9, 11], clip: [6], center: [2, 3, 7, 12],
    widths: [150, 100, 78, 110, 200, 220, 68, 80, 420, 78, 200, 124] });
  // いらないシートを消して、並び順をそろえる
  const keep = ['まとめ', '見込み客一覧', '訪問の一覧'];
  book.getSheets().forEach(s => { if (keep.indexOf(s.getName()) < 0) try { book.deleteSheet(s); } catch (e) {} });
  keep.forEach((nm, i) => { const s = book.getSheetByName(nm); book.setActiveSheet(s); book.moveActiveSheet(i + 1); });
  book.setActiveSheet(book.getSheetByName('まとめ'));
  return { url: book.getUrl(), at: d.at };
}
/** 一回だけ（エディタから）：取り込んだ営業先の住所を地図用に先に調べておく（1回で調べるのは時間の許す分だけ） */
function nippoGeoWarm() {
  const pos = mapPosCache_(), add = [], t0 = Date.now();
  const comps = eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD));
  for (let i = 0; i < comps.length && Date.now() - t0 < 300000; i++) {
    const a = String(comps[i]['住所'] || '').normalize('NFKC').trim();
    if (!a || pos.cache[a]) continue;
    add.length = Math.min(add.length, 39); // 1回40件の制限をここでは外す
    const before = add.length; mapGeo_(a, pos.cache, add);
    if (add.length > before) pos.sh.appendRow(add[add.length - 1]);
  }
  Logger.log('住所を調べた：' + Object.keys(pos.cache).length + '件（のこりは次に実行）');
}

// ===================== ミッションを管理者がアプリで作る（2026-12-04 勝江さん） =====================
// 「取り組み」の表に1行ずつ入る。くわしい設定は「設定（さわらない）」の列にまとめて入れ、
// 人が読むための列（分け方・目標・だれが・どこを・始める日・期限・知らせ・作った人）も一緒に書く。
// 期限を決めたミッションは、毎朝8時ごろ（月〜金）に msnDaily が営業へLINEで知らせる。
const MSN_COLS = ['分け方', '目標', 'だれが', 'どこを', '始める日', '期限', '知らせ', '作った人', '設定（さわらない）'];
const MSN_M = {
  visits: ['訪問した件数', '件'], cards: ['名刺の枚数', '枚'], ab: ['見込み客（ランクA・B）', '件'], trial: ['試食を出した件数', '件'],
  apply: ['契約（新規申請）の件数', '件'], meals: ['契約の食数', '食'],
  done: ['回り終えた得意先', '件'], seen: ['訪問した得意先', '件'], res: ['結果の件数', '件'], plus: ['増えた食数', '食']
};
const MSN_SHINKI = ['visits', 'cards', 'ab', 'trial', 'apply', 'meals'], MSN_KIZON = ['done', 'seen', 'res', 'plus'];
function msnCfg_(s) { try { const o = JSON.parse(String(s || '')); return o && typeof o === 'object' ? o : null; } catch (e) { return null; } }
function msnAdmin_(code) { const me = eigyoMe_(code); if (!eigyoSeeAll_(me)) throw new Error('ミッションを作れるのは管理者だけです'); return me; }
/** このミッションをやる営業（テスト用の人は「全員」に入れない） */
function msnPeople_(plan) {
  const s = roleHolders_('営業').map(x => x.name).filter((n, i, a) => a.indexOf(n) === i), w = plan.cfg && plan.cfg.who; // 同じ名前が担当者の表に2行あっても1人に数える
  return w && w.length ? s.filter(n => w.indexOf(n) >= 0) : s.filter(n => !/テスト/.test(n));
}
/** コース → 営業所（特別食システムの得意先マスタから。6時間おぼえておく） */
function msnCourseArea_() {
  const ca = CacheService.getScriptCache(), hit = ca.get('msnCourseArea');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const m = {};
  try {
    const v = SpreadsheetApp.openById(prop_('SPECIAL_ID')).getSheetByName('得意先マスタ').getDataRange().getValues(), h = v[0];
    const cc = h.indexOf('配送コース'), co = h.indexOf('営業所'), cnt = {};
    v.slice(1).forEach(r => { if (r[cc] && r[co]) { const k = normCourse_(r[cc]); (cnt[k] = cnt[k] || {})[r[co]] = (cnt[k][r[co]] || 0) + 1; } });
    annaiCust_().forEach(c => { if (!(c.course in m)) { const x = cnt[normCourse_(c.course)]; m[c.course] = x ? Object.keys(x).sort((a, b) => x[b] - x[a])[0] : ''; } });
    ca.put('msnCourseArea', JSON.stringify(m), 21600);
  } catch (e) {}
  return m;
}
function msnAreas_() {
  const m = msnCourseArea_(), ac = {};
  annaiCust_().forEach(c => { const a = m[c.course]; if (a) ac[a] = (ac[a] || 0) + 1; });
  const cs = {}; annaiCust_().forEach(c => cs[c.course] = 1);
  const res = Object.keys(ac).map(k => ({ area: k, count: ac[k], courses: Object.keys(cs).filter(c => m[c] === k) }));
  const rest = Object.keys(cs).filter(c => !m[c]); // 営業所が分からないコース（新ダイセル・別弁など）は「その他」にまとめる（2026-12-11）
  if (rest.length) res.push({ area: 'その他', count: annaiCust_().filter(c => !m[c.course]).length, courses: rest, other: 1 });
  return res;
}
function msnJa_(d) { const m = String(d).match(/^(\d{4})\/(\d{2})\/(\d{2})/); return m ? Number(m[2]) + '月' + Number(m[3]) + '日' : ''; }
function msnDiff_(a, b) { const f = s => { const p = s.split('/').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]); }; return Math.round((f(b) - f(a)) / 86400000); }
function msnGoalText_(g) {
  const lab = g.key === 'res' ? '「' + g.result + '」の件数' : MSN_M[g.key][0];
  return g.mode === 'all' ? lab + '：対象を全部' : lab + '：' + g.n + MSN_M[g.key][1] + (g.mode === 'sum' ? '（全員の合計）' : '（一人あたり）');
}
/** 管理者：ミッションを作る・直す */
function msnSave(code, m) {
  const me = msnAdmin_(code);
  m = m || {};
  const name = String(m.name || '').trim(), c = m.cfg || {};
  if (!name) throw new Error('ミッションの名前を入れてください');
  if (name.length > 40) throw new Error('ミッションの名前は40文字までにしてください');
  if (c.type !== 'shinki' && c.type !== 'kizon') throw new Error('何のミッションかを選んでください');
  const kizon = c.type === 'kizon';
  const results = kizon ? (m.results || []).map(x => String(x).trim()).filter((x, i, a) => x && a.indexOf(x) === i) : [];
  if (kizon && !results.length) throw new Error('結果のボタンを1つ以上入れてください');
  if (results.some(x => x.indexOf('・') >= 0)) throw new Error('結果の名前に「・」は使えません');
  const done = (m.done || []).filter(x => results.indexOf(x) >= 0);
  if (kizon && !done.length) throw new Error('「済みにする」結果を1つ以上選んでください');
  const today = annaiToday_(), start = nippoDay_(c.start) || today, dl = c.deadline ? nippoDay_(c.deadline) : '';
  if (c.deadline && !dl) throw new Error('期限の日付が読めません');
  if (dl && dl < start) throw new Error('期限が、始める日より前になっています');
  const okKeys = kizon ? MSN_KIZON : MSN_SHINKI;
  const goals = (c.goals || []).filter(g => g && okKeys.indexOf(g.key) >= 0).map(g => {
    const o = { key: g.key, mode: g.mode === 'all' && (g.key === 'done' || g.key === 'seen') ? 'all' : g.mode === 'sum' ? 'sum' : 'each', n: Math.max(0, Math.floor(Number(g.n) || 0)) };
    if (g.key === 'res') o.result = String(g.result || '');
    return o;
  }).filter(g => (g.mode === 'all' || g.n > 0) && (g.key !== 'res' || results.indexOf(g.result) >= 0));
  const sales = roleHolders_('営業').map(x => x.name);
  const who = (c.who || []).filter(n => sales.indexOf(n) >= 0);
  let where = { kind: 'all', list: [] };
  if (kizon && c.where && ['area', 'course', 'sheet'].indexOf(c.where.kind) >= 0) {
    where = { kind: c.where.kind, list: (c.where.list || []).map(String).filter(Boolean) };
    if (where.kind !== 'sheet' && !where.list.length) throw new Error(where.kind === 'area' ? '営業所を選んでください' : 'コースを選んでください');
  }
  const r0 = c.rem || {};
  const rem = dl ? { days: (r0.days || []).filter(x => ['mon', '7', '3', '1', '0'].indexOf(String(x)) >= 0).map(String), to: r0.to === 'late' ? 'late' : 'all', boss: !!r0.boss, over: !!r0.over } : null;
  const cfg = { type: c.type, big: String(c.big || ''), kid: String(c.kid || ''), bigName: String(c.bigName || ''), kidName: String(c.kidName || ''),
    goals: goals, who: who, where: where, rivals: kizon ? [] : (c.rivals || []).map(String).filter(Boolean).slice(0, 20), start: start, deadline: dl, rem: rem, askMeals: kizon && goals.some(g => g.key === 'plus') };
  const priceAt = kizon && results.indexOf(m.priceAt) >= 0 ? m.priceAt : '';
  const remText = !rem ? '' : (rem.days.map(x => ({ mon: '毎週月曜', '7': '7日前', '3': '3日前', '1': '前の日', '0': '当日' })[x]).join('・') || 'なし') + '／' + (rem.to === 'late' ? '遅れている人だけ' : '全員') + (rem.boss ? '／遅れは管理者にも' : '') + (rem.over ? '／過ぎたら毎朝' : '');
  const whereText = !kizon ? (cfg.rivals.length ? 'ねらい：' + cfg.rivals.join('・') : '新規営業') : where.kind === 'all' ? '全部の得意先' : where.kind === 'sheet' ? '「対象の得意先」の表' : (where.kind === 'area' ? '営業所：' : 'コース：') + where.list.join('・');
  const set = { '取り組み': name, '結果の選択肢（・区切り）': results.join('・'), '済みにする結果（・区切り）': done.join('・'),
    '対象': !kizon ? '（新規営業）' : where.kind === 'sheet' ? '対象の得意先' : '全得意先', '使用中': true, 'メモ': String(m.memo || '').slice(0, 1000), '単価を記録する結果': priceAt,
    '分け方': [cfg.bigName, cfg.kidName].filter(Boolean).join(' ＞ '), '目標': goals.map(msnGoalText_).join(' ／ '), 'だれが': who.length ? who.join('・') : '全員', 'どこを': whereText,
    '始める日': start, '期限': dl, '知らせ': remText, '作った人': me.name, '設定（さわらない）': JSON.stringify(cfg) };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = annaiSs_(), sh = ss.getSheetByName('取り組み');
    if (!sh) throw new Error('「取り組み」の表が見つかりません');
    let h = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    MSN_COLS.forEach(k => { if (h.indexOf(k) < 0) { h.push(k); sh.getRange(1, h.length).setValue(k).setFontWeight('bold'); } });
    const ni = h.indexOf('取り組み');
    const names = sh.getLastRow() > 1 ? sh.getRange(2, ni + 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]) : [];
    const at = names.indexOf(name);
    if (m.isNew && at >= 0) throw new Error('同じ名前のミッションがもうあります。名前を変えてください');
    if (!m.isNew && at < 0) throw new Error('直すミッションが見つかりません：' + name);
    const row = at >= 0 ? at + 2 : sh.getLastRow() + 1;
    const cur = at >= 0 ? sh.getRange(row, 1, 1, h.length).getValues()[0] : h.map(() => '');
    if (at >= 0) delete set['作った人'];
    h.forEach((k, i) => { if (k in set) cur[i] = set[k]; });
    const rg = sh.getRange(row, 1, 1, h.length);
    ['始める日', '期限', '設定（さわらない）'].forEach(k => sh.getRange(row, h.indexOf(k) + 1).setNumberFormat('@'));
    rg.setValues([cur]);
    const ks = ss.getSheetByName('訪問記録');
    if (ks && cfg.askMeals) { const kh = ks.getRange(1, 1, 1, ks.getLastColumn()).getDisplayValues()[0]; if (kh.indexOf('増えた食数') < 0) ks.getRange(1, kh.length + 1).setValue('増えた食数').setFontWeight('bold'); }
  } finally { lock.releaseLock(); }
  let trig = true;
  try { if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'msnDaily')) ScriptApp.newTrigger('msnDaily').timeBased().atHour(8).nearMinute(0).everyDays(1).inTimezone('Asia/Tokyo').create(); } catch (e) { trig = false; }
  return { name: name, trigger: trig };
}
/** 管理者：止める・また始める・消す（記録が1件もないときだけ消せる） */
function msnEnd(code, name, how) {
  msnAdmin_(code);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = annaiSs_().getSheetByName('取り組み'), h = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    const names = sh.getRange(2, h.indexOf('取り組み') + 1, Math.max(sh.getLastRow() - 1, 1), 1).getDisplayValues().map(r => r[0]);
    const at = names.indexOf(name);
    if (at < 0) throw new Error('ミッションが見つかりません');
    if (how === 'delete') {
      if (annaiRows_('訪問記録').some(r => r['目的'] === name)) throw new Error('記録が入っているので消せません。「止める」を使ってください');
      sh.deleteRow(at + 2);
    } else sh.getRange(at + 2, h.indexOf('使用中') + 1).setValue(how === 'on');
  } finally { lock.releaseLock(); }
  return { name: name, how: how };
}
/** 目標ごとの今の数字。only を渡すとその人の分だけ（全員の合計は出す） */
function msnCalc_(plan, only) {
  const c = plan.cfg || {}, goals = c.goals || [], people = msnPeople_(plan), today = annaiToday_();
  const st = nippoDay_(c.start) || '2000/01/01', dl = nippoDay_(c.deadline) || '';
  const inP = d => { d = nippoDay_(d); return !!d && d >= st; };
  const by = {}; goals.forEach((g, i) => by[i] = {});
  const add = (i, n, v) => { if (n) by[i][n] = (by[i][n] || 0) + v; };
  let listN = 0;
  if (c.type === 'shinki') {
    const need = k => goals.some(g => g.key === k);
    const rv = (c.rivals || []).map(eigyoNorm_).filter(Boolean);
    let recs = [];
    if (need('visits') || need('ab') || need('trial')) {
      recs = eigyoRows_(eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD)).filter(r => inP(r['訪問日']) && !/テスト/.test(r['会社名']));
      if (rv.length) recs = recs.filter(r => { const x = eigyoNorm_(r['今の弁当業者']); return x && rv.some(k => x.indexOf(k) >= 0 || k.indexOf(x) >= 0); });
    }
    const comp = {};
    if (need('ab')) eigyoRows_(eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD)).forEach(x => comp[x['営業先ID']] = x);
    const cards = need('cards') ? eigyoRows_(eigyoSheet_(MEISHI_SHEET, MEISHI_HEAD)).filter(r => inP(r['もらった日'])) : [];
    let apps = [];
    if (need('apply') || need('meals')) {
      const sh = ss_().getSheetByName(SHEET_NAME);
      if (sh && sh.getLastRow() > 1) { const v = sh.getDataRange().getDisplayValues(), h = v[0]; apps = v.slice(1).map(r => { const o = {}; h.forEach((k, j) => o[k] = r[j]); return o; }).filter(r => inP(r['受付日時']) && !/テスト/.test(String(r['得意先名']))); }
    }
    goals.forEach((g, i) => {
      if (g.key === 'visits') recs.forEach(r => add(i, r['営業担当'], 1));
      if (g.key === 'trial') recs.forEach(r => { const t = String(r['試食'] || '').trim(); if (t && !/^(なし|無し|ない|しない|未|×|-)/.test(t)) add(i, r['営業担当'], 1); });
      if (g.key === 'ab') { const seen = {}; recs.forEach(r => { const x = comp[r['営業先ID']], k = r['営業担当'] + '|' + r['営業先ID']; if (x && /^[AB]/.test(String(x['見込み'] || '')) && !seen[k]) { seen[k] = 1; add(i, r['営業担当'], 1); } }); }
      if (g.key === 'cards') cards.forEach(r => add(i, r['営業担当'], 1));
      if (g.key === 'apply') apps.forEach(r => add(i, r['申請者'], 1));
      if (g.key === 'meals') apps.forEach(r => add(i, r['申請者'], Number(String(r['基本個数'] || '').normalize('NFKC').replace(/[^\d.]/g, '')) || 0));
    });
  } else {
    const list = annaiTargets_(plan), ids = {}; list.forEach(x => ids[x.id] = 1); listN = list.length;
    const recs = annaiRows_('訪問記録').filter(r => r['目的'] === plan.name && ids[r['得意先ID']]);
    const last = {}; recs.forEach(r => last[r['得意先ID']] = r);
    goals.forEach((g, i) => {
      if (g.key === 'plus') { recs.forEach(r => add(i, r['営業担当'], Number(String(r['増えた食数'] || '').normalize('NFKC').replace(/[^\d.\-]/g, '')) || 0)); return; }
      Object.keys(last).forEach(id => {
        const r = last[id];
        if (g.key === 'seen' || (g.key === 'done' && plan.done.indexOf(r['結果']) >= 0) || (g.key === 'res' && r['結果'] === g.result)) add(i, r['営業担当'], 1);
      });
    });
  }
  const np = Math.max(people.length, 1);
  return {
    plan: plan.name, type: c.type || '', start: c.start || '', deadline: dl, left: dl ? msnDiff_(today, dl) : null, people: only ? people.filter(n => n === only) : people, only: only || '',
    goals: goals.map((g, i) => {
      const total = Object.keys(by[i]).reduce((a, k) => a + by[i][k], 0);
      const mine = {}; (only ? [only] : people.concat(Object.keys(by[i]).filter(k => people.indexOf(k) < 0))).forEach(n => mine[n] = by[i][n] || 0);
      return { label: g.key === 'res' ? '「' + g.result + '」の件数' : MSN_M[g.key][0], unit: MSN_M[g.key][1], mode: g.mode,
        target: g.mode === 'all' ? listN : g.mode === 'sum' ? g.n : g.n * np, each: g.mode === 'all' ? null : g.mode === 'sum' ? Math.ceil(g.n / np) : g.n, total: total, by: mine };
    })
  };
}
function msnProg(code, planName) {
  const me = annaiMe_(code);
  return msnCalc_(annaiPlan_(planName), me.all ? '' : me.name);
}
function msnPush_(s, text) {
  const testTo = prop_('TEST_TO');
  try {
    if (testTo) { if (prop_('LINE_TOKEN')) linePush_(testTo, '【テスト・本来は ' + s.name + ' さん宛】\n' + text); return; }
    if (s.line && prop_('LINE_TOKEN')) { linePush_(s.line, text); return; }
  } catch (e) {}
  if (s.mail) { try { MailApp.sendEmail(s.mail, text.split('\n')[0], text); } catch (e) {} }
}
/** 毎朝（月〜金）：期限のあるミッションの注意の知らせ。金曜は土日に当たる分もまとめて送る */
function msnDaily() {
  const now = new Date(), today = annaiToday_(), wd = Number(Utilities.formatDate(now, 'Asia/Tokyo', 'u'));
  if (wd >= 6) return;
  const p = PropertiesService.getScriptProperties();
  let sent = {}; try { sent = JSON.parse(p.getProperty('MSN_SENT') || '{}'); } catch (e) {}
  const keep = {};
  annaiPlans_().filter(x => x.on && x.cfg && x.cfg.rem && nippoDay_(x.cfg.deadline) && !(nippoDay_(x.cfg.start) > today)).forEach(x => {
    if (sent[x.name] === today) { keep[x.name] = today; return; }
    try { if (msnRemind_(x, today, wd, false)) keep[x.name] = today; } catch (e) { console.log('msnDaily ' + x.name + ' ' + e); }
  });
  p.setProperty('MSN_SENT', JSON.stringify(keep));
}
/** 1つのミッションの知らせ。dry が true なら送らずに文だけ返す（管理者の画面の「知らせの見本」） */
function msnRemind_(plan, today, wd, dry) {
  const c = plan.cfg, rem = c.rem, dl = nippoDay_(c.deadline), left = msnDiff_(today, dl);
  const offs = wd === 5 ? [0, 1, 2] : [0];
  const fire = dry || (left >= 0 && rem.days.indexOf('mon') >= 0 && wd === 1) || offs.some(o => left - o >= 0 && rem.days.indexOf(String(left - o)) >= 0) || (left < 0 && rem.over && left >= -14);
  if (!fire) return false;
  const d = msnCalc_(plan, '');
  const open = d.goals.filter(g => g.target > 0 && g.total < g.target);
  if (!dry && d.goals.length && !open.length) return false; // 目標に全部届いていれば知らせない
  const span = Math.max(msnDiff_(nippoDay_(c.start) || today, dl), 1), pace = Math.min(Math.max(msnDiff_(nippoDay_(c.start) || today, today) / span, 0), 1);
  const head = '【ミッション】' + plan.name + '\n' + (left > 0 ? '期限まで あと' + left + '日です（' + msnJa_(dl) + 'まで）。' : left === 0 ? '今日が期限です（' + msnJa_(dl) + '）。' : '期限（' + msnJa_(dl) + '）を ' + (-left) + '日 過ぎています。');
  const link = '\n\nアプリを開く：' + PAGES_URL + '?openExternalBrowser=1';
  const staff = staffList_(), late = [], out = [];
  d.people.forEach(n => {
    const lines = [n + 'さん']; let behind = false, rest = false;
    d.goals.forEach(g => {
      if (g.each == null) {
        const r = Math.max(g.target - g.total, 0);
        lines.push('・' + g.label + '　全員で ' + g.total + ' / ' + g.target + g.unit + (r ? '（あと' + r + g.unit + '）' : '（達成）'));
        if (r) { rest = true; if (g.total < g.target * pace) behind = true; }
      } else {
        const v = g.by[n] || 0, r = Math.max(g.each - v, 0);
        lines.push('・' + g.label + '　' + v + ' / ' + g.each + g.unit + (r ? '（あと' + r + g.unit + (left > 0 ? '。1日 ' + Math.ceil(r / left) + g.unit + 'ずつ' : '') + '）' : '（達成）'));
        if (r) { rest = true; if (v < g.each * pace) behind = true; }
      }
    });
    if (!d.goals.length) rest = true;
    if (behind || (left < 0 && rest)) late.push(lines.join('\n'));
    if (rem.to === 'all' ? true : (behind || (left <= 0 && rest))) out.push({ name: n, text: head + '\n\n' + lines.join('\n') + (rest ? '' : '\n目標に届いています。ありがとうございます。') + link });
  });
  const boss = rem.boss && late.length ? head + '\n\nこのままでは間に合わない人：\n\n' + late.join('\n\n') + link : '';
  if (dry) return { to: out, boss: boss };
  out.forEach(o => { const s = staff.find(x => x.name === o.name); if (s) msnPush_(s, o.text); });
  if (boss) roleHolders_('営業責任者').concat(roleHolders_('報告')).filter((s, i, a) => a.findIndex(t => t.name === s.name) === i).forEach(s => msnPush_(s, boss));
  return true;
}
/** 管理者：今日送るとしたらどんな知らせになるかを、送らずに見る */
function msnPreview(code, planName) {
  msnAdmin_(code);
  const plan = annaiPlan_(planName);
  if (!plan.cfg || !plan.cfg.rem || !nippoDay_(plan.cfg.deadline)) return { to: [], boss: '', none: true };
  return msnRemind_(plan, annaiToday_(), 0, true);
}

/* ===================== アプリの記録を社長のフォームへ送る・重なりをまとめる（2026-12-04 追加） =====================
 * 社長のフォームの回答の表は、持ち主が別のアカウントで、こちらからは書き込めない（見るだけ）。
 * そのため、アプリで入れた訪問の記録は、社長のフォーム（花梨ー営業日報・他社状況）へ「回答として送る」形で表に足す。
 * 送った記録はフォームの表からアプリへ戻ってくるが、同じ担当・同じ訪問日・同じ会社（書き方の少しの違いは同じとみなす）の
 * アプリの記録があれば、新しく作らずにその記録に結びつける（＝先に入れた方を残す）。
 */
const NIPPO_FORM_POST = 'https://docs.google.com/forms/d/e/FORM_ID_HIDDEN/formResponse';
function nippoDay_10_(s) { return String(s || '').replace(/-/g, '/').slice(0, 10); }
/** 会社名が同じとみなせるか（株式会社などを除いて同じ／片方がもう片方を含む／頭から2文字以上そろい、短い方の6割以上が同じ） */
function nippoSame_(a, b) {
  const f = s => eigyoNorm_(s).replace(/[()（）]/g, '');
  a = f(a); b = f(b);
  if (!a || !b) return false;
  if (a === b) return true;
  if (a.length >= 2 && b.length >= 2 && (a.indexOf(b) >= 0 || b.indexOf(a) >= 0)) return true;
  let i = 0; while (i < a.length && i < b.length && a[i] === b[i]) i++;
  return i >= 2 && i / Math.min(a.length, b.length) >= 0.6;
}
/** フォームへ1件送る。o = {day, who, rival, name, addr, meals, price, talk} */
function nippoFormPost_(o) {
  const m = String(o.day || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  const v = s => String(s == null ? '' : s).trim();
  if (!m || !v(o.name)) return false;
  const payload = {
    'entry.1408499173_month': String(Number(m[2])), 'entry.1408499173_day': String(Number(m[3])),
    'entry.1299101898': v(o.who).split(/\s/)[0], 'entry.679420519': v(o.rival) || '未記入',
    'entry.644833661': v(o.name), 'entry.1556829238': v(o.addr) || '未記入', 'entry.266628271': v(o.meals) || '未記入',
    'entry.1816502442': v(o.price), 'entry.45787034': v(o.talk) || '（コメントなし）'
  };
  const res = UrlFetchApp.fetch(NIPPO_FORM_POST, { method: 'post', payload: payload, muteHttpExceptions: true });
  return res.getResponseCode() === 200;
}
/** アプリの記録1行をフォームへ送って、送ったことを記録に残す（テストの人・フォームから来た記録・送信済みは送らない） */
function nippoSendRow_(kh, r, comp) {
  if (!r || r['記録方法'] === 'フォーム' || r['フォームの受付'] || r['フォームへ送信'] || /テスト/.test(r['営業担当'] + r['会社名'])) return null;
  let ok = false;
  try { ok = nippoFormPost_({ day: nippoDay_10_(r['訪問日']), who: r['営業担当'], rival: r['今の弁当業者'], name: r['会社名'], addr: (comp || {})['住所'], meals: r['今の食数'], price: r['今の単価'], talk: r['話した内容'] }); } catch (e) {}
  eigyoSet_(kh, r._row, { 'フォームへ送信': (ok ? '送信済み ' : '失敗 ') + now_() });
  return ok;
}
/** 今ある重なりをまとめる。同じ担当・同じ訪問日・同じ会社で、アプリの記録とフォームから来た記録の両方があるとき、先に入れた方を残す。
 *  dry=true なら調べるだけ。アプリが先 → フォームから来た記録を消し、その受付の印をアプリの記録に移す（2つに分かれた会社も1つに戻す）。 */
function nippoDedupe_(dry) {
  const ss = ss_(), sh = eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD), kh = eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD);
  const recs = eigyoRows_(kh), comps = eigyoRows_(sh);
  const t = s => new Date(String(s || '').replace(/-/g, '/')).getTime() || 0;
  const apps = recs.filter(r => r['記録ID'] && r['記録方法'] !== 'フォーム' && !r['フォームの受付'] && !/テスト/.test(r['営業担当']));
  const keep = [], formFirst = [];
  recs.filter(r => r['記録方法'] === 'フォーム' && r['フォームの受付']).forEach(F => {
    const i = apps.findIndex(A => A['営業担当'] === F['営業担当'] && nippoDay_10_(A['訪問日']) === nippoDay_10_(F['訪問日']) && nippoSame_(A['会社名'], F['会社名']));
    if (i < 0) return;
    const A = apps[i];
    if (t(A['登録日時']) <= t(F['登録日時'])) { apps.splice(i, 1); keep.push([A, F]); } else formFirst.push([A, F]);
  });
  const line = p => p[0]['営業担当'] + '　' + nippoDay_10_(p[0]['訪問日']) + '　残す：' + p[0]['会社名'] + '（' + p[0]['記録方法'] + ' ' + p[0]['登録日時'] + '）　消す：' + p[1]['会社名'] + '（フォーム ' + p[1]['登録日時'] + '）';
  const delRows = keep.map(p => p[1]._row);
  const remaining = recs.filter(r => delRows.indexOf(r._row) < 0);
  const compDel = Object.keys(keep.filter(p => p[1]['営業先ID'] !== p[0]['営業先ID']).reduce((o, p) => (o[p[1]['営業先ID']] = 1, o), {}))
    .filter(id => /^EF/.test(id) && !remaining.some(r => r['営業先ID'] === id)).map(id => comps.filter(c => c['営業先ID'] === id)[0]).filter(Boolean);
  const result = { まとめる: keep.map(line), 消す会社: compDel.map(c => c['会社名']), フォームが先だった: formFirst.map(p => p[0]['会社名'] + '／' + p[1]['会社名']) };
  if (dry || !keep.length) return result;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const st = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmm');
    [EIGYO_SHEET, KIROKU_SHEET].forEach(n => ss.getSheetByName(n).copyTo(ss).setName(n + '_控え_' + st));
    keep.forEach(p => eigyoSet_(kh, p[0]._row, { 'フォームの受付': p[1]['フォームの受付'], 'フォームへ送信': '本人がフォームにも入力' }));
    delRows.sort((a, b) => b - a).forEach(r => kh.deleteRow(r));
    compDel.map(c => c._row).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  } finally { lock.releaseLock(); }
  return result;
}
function nippoDedupePreview() { Logger.log(JSON.stringify(nippoDedupe_(true), null, 1)); }
function nippoDedupeRun() { Logger.log(JSON.stringify(nippoDedupe_(false), null, 1)); }
/** アプリだけに入っていて、まだ社長のフォームの表に無い記録を送る（from 以降の訪問日。dry=true なら調べるだけ） */
function nippoBackfill_(from, dry) {
  const sh = eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD), kh = eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD);
  const comps = {}; eigyoRows_(sh).forEach(c => comps[c['営業先ID']] = c);
  const form = nippoFormRows_(), who = nippoStaffMap_();
  const list = eigyoRows_(kh).filter(r => r['記録ID'] && r['記録方法'] !== 'フォーム' && !r['フォームの受付'] && !r['フォームへ送信'] && !/テスト/.test(r['営業担当'] + r['会社名']) && nippoDay_10_(r['訪問日']) >= from)
    .filter(r => !form.some(f => who(f['報告者']) === r['営業担当'] && nippoVisitDay_(f['訪問日'], f['タイムスタンプ']) === nippoDay_10_(r['訪問日']) && nippoSame_(f['客先名'], r['会社名'])));
  const out = list.map(r => r['営業担当'] + '　' + nippoDay_10_(r['訪問日']) + '　' + r['会社名'] + '　' + r['今の弁当業者'] + '　' + r['今の食数'] + '　' + r['話した内容'].replace(/\n/g, ' '));
  if (dry) return out;
  return list.map((r, i) => out[i] + ' → ' + (nippoSendRow_(kh, r, comps[r['営業先ID']]) ? '送った' : '送れなかった'));
}
function nippoBackfillPreview() { Logger.log(JSON.stringify(nippoBackfill_('2026/12/04', true), null, 1)); }
function nippoBackfillRun() { Logger.log(JSON.stringify(nippoBackfill_('2026/12/04', false), null, 1)); }

/* =====================================================================
 * クレーム即時対応（2026-12-07 追加・チャットより）
 *  入れる（事務所・営業・エリア長。配送員の分はエリア長）→ 担当営業にすぐ届く
 *  → 担当が「確認した」→ 対応を選ぶ → 途中の報告 → 「対応した」で完了
 *  → 関係者（担当・営業責任者・報告・入れた人・配送ミスはエリア長）に毎回知らせる
 *  → 完了したら「クレーム記録」の表に残る（ずっとたまる）
 *  試運転中（スクリプトプロパティ CLM_LIVE が 1 でない間）は、知らせを「報告」の人だけに送る
 * ===================================================================== */
const CLM_SHEET = 'クレーム記録', CLM_LOG = 'クレーム経過', CLM_AREA = 'クレーム担当の地域', CLM_TAKER = 'クレーム受付の人';
const CLM_INFO_ID = 'DRIVE_ID_HIDDEN'; // 得意先情報（デリの全コース・順番・住所・電話・単価・平均食数・よみ）
const CLM_DELI_ID = 'DRIVE_ID_HIDDEN'; // 台帳_得意先（デリ）：得意先CD・住所
const CLM_HEAD = ['番号', '発生日時', '種類', '営業対応', '企業名', '得意先CD', 'コース', 'エリア', '内容', '内容詳細', '入れた人', '状態', '確認日時', 'とった対応', '結果', '完了日時', '催促', '受けた人', '現物の所在', '現物の係', '現物催促', '現物リンク', '写真', '本社到着日', '催促2', '催促3', '原因', '再発防止'];
const CLM_PHOTO_PARENT = 'DRIVE_ID_HIDDEN'; // 新規取引申請アプリのフォルダー（この中に「クレーム写真」を作る）
const CLM_GEN = ['先方にある（回収待ち）', '現地で回収した（車の中）', '営業所に置いた', '本社営業に渡した', '工場長に渡した', '営業の机に置いた', 'ほかの人に渡した', '原因を調べ中', '保管・終わり', '現物なし'];
const CLM_GEN_REMIND_MIN = 60;
const CLM_GEN_DONE = ['本社営業に渡した', '工場長に渡した', '営業の机に置いた']; // ここまで届けば追いかけ終わり
const CLM_GEN_CHASE_MIN = 60; // 届くまで、変わらないまま1時間ごとに知らせる（朝8時〜夕方6時だけ）
const CLM_DRV = '配送員の名前';
const CLM_DRV_DEFAULT = [ // 配送シフト（26.12.07）のコース担当より。エリアは「・」で区切ると両方に出る
  ['島津', '本社'], ['永成', '本社'], ['田中', '本社'], ['的埜', '本社'], ['山田', '本社・姫路'], ['藤尾', '本社'], ['安部', '本社'], ['高村', '本社'], ['山本', '本社'], ['喜田', '本社'], ['水瀬', '本社'], ['木村', '本社'], ['高馬', '本社'], ['星川', '本社'], ['川元 奈々', '本社・姫路'],
  ['麦倉 晃広', '姫路'], ['麦倉 かおり', '姫路'], ['畑野', '姫路'], ['中山', '姫路'], ['對馬', '姫路'], ['川元 昇', '姫路'], ['北村', '姫路'],
  ['玉田', '日鉄'], ['松岡', '日鉄'], ['汐田', '日鉄'], ['横野', '本社'], ['菅原', '本社'],
  ['山崎 祐', 'IHI'], ['小林', 'IHI'], ['汐江', 'IHI'], ['寿賀', 'IHI'],
  ['鵜飼', '滝野'], ['西村', '滝野'], ['人見', '滝野'], ['清水', '滝野'], ['大西', '滝野'], ['阿部', '滝野'],
  ['金井', '三田'], ['三好', '三田'], ['伊波', '三田'], ['青野', '三田'], ['勝目', '三田'], ['水野', '三田']];
const CLM_CATS = { '製造クレーム': ['異物混入ビニール', '異物混入他', '昆虫混入', '毛髪混入', '異臭', '腐敗', '欠品', 'その他'], '配送ミス': ['持出忘れ', '納品数間違い', '備品忘れ', '回収忘れ', '時間遅れ', 'その他'] };
const CLM_MISS_CAUSES = ['積み込みの数・品の確認もれ', '伝票・指示の見まちがい', '数の変更が伝わっていない', '回収・備品の確認もれ', '時間が足りない（渋滞・積みおくれ）', '代走でコースに不慣れ', 'その他']; // 2026-12-15 配送ミスの原因（穴を埋める台本2番・クロードの案）
const CLM_ACTS = ['すぐ電話する', 'すぐ訪問する', '代わりの品を届ける', '製造部に確認する', '配送に確認する', 'その他'];
const CLM_AREA_DEFAULT = [ // フォローエリア設定（令和7年8月18日～、勝江さんのスキャンした地図より。住所別）
  ['姫路市', '本多'], ['たつの市', '本多'], ['相生市', '本多'], ['神崎郡', '本多'], ['朝来市', '本多'], ['加西市', '本多'],
  ['多可郡', '安藤'], ['西脇市', '安藤'], ['加東市', '安藤'], ['丹波市', '安藤'], ['丹波篠山市', '安藤'], ['篠山市', '安藤'], ['三田市', '安藤'],
  ['高砂市', '廣澤'], ['加古川市', '廣澤'], ['加古郡', '廣澤'], ['小野市', '廣澤'], ['三木市', '廣澤'], ['神戸市西区', '廣澤'], ['神戸市垂水区', '廣澤'], ['神戸市須磨区', '廣澤'], ['神戸市長田区', '廣澤'],
  ['神戸市北区', ''], ['明石市', ''], ['揖保郡', '']];
const CLM_REMIND_MIN = 10;
const CLM_REMIND2_MIN = 15; // 2026-12-15 15分でほかのエリア長全員・勝江さんへ（事務所は10分に移した）
const CLM_REMIND3_MIN = 30; // 2026-12-15 勝江さん：配送ミスは、担当の営業が30分以内に得意先へ一報（「対応を選ぶ」を押す）

function clmSheet_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#10223a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    if (name === CLM_DRV) { sh.getRange(2, 1, CLM_DRV_DEFAULT.length, 2).setValues(CLM_DRV_DEFAULT); sh.setColumnWidth(1, 160); sh.setColumnWidth(2, 160); }
    if (name === CLM_AREA) { sh.getRange(2, 1, CLM_AREA_DEFAULT.length, 2).setValues(CLM_AREA_DEFAULT); sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 140); }
    if (name === CLM_SHEET) { sh.getRange('B:B').setNumberFormat('@'); [60, 130, 100, 80, 220, 80, 120, 80, 120, 320, 140, 80, 130, 140, 320, 130, 130].forEach((w, i) => sh.setColumnWidth(i + 1, w)); }
  } else if (String(sh.getRange(1, head.length).getValue()) !== head[head.length - 1]) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#10223a').setFontColor('#ffffff'); // 列が増えたときは見出しを足す
  }
  return sh;
}

function clmMe_(code) {
  const me = staff_(code);
  if (!me) throw new Error('合言葉が違います');
  if (!['事務所', '営業', 'エリア長', '工場長', '製造', '営業責任者', '報告', '社長'].some(r => hasRole_(me, r))) throw new Error('この画面は、事務所・営業・エリア長・工場長・製造・管理者が使えます');
  return me;
}

function clmSales_() { return roleHolders_('営業').map(x => x.name).filter((n, i, a) => n && a.indexOf(n) === i && !/テスト/.test(n)); }

/** 営業の名前を、担当者表の正式な名前に合わせる（「本多」→「本多 泰成」など） */
function clmSalesName_(short) {
  short = String(short || '').replace(/\s/g, '');
  if (!short) return '';
  return clmSales_().find(n => n.replace(/\s/g, '').indexOf(short) === 0) || '';
}

function clmAreaMap_() {
  const v = clmSheet_(CLM_AREA, ['市区町村', '営業']).getDataRange().getDisplayValues().slice(1);
  const m = {}; v.forEach(r => { if (r[0]) m[String(r[0]).trim()] = clmSalesName_(r[1]); });
  return m;
}

function clmCity_(addr) {
  const a = String(addr || '').normalize('NFKC').replace(/^兵庫県/, '');
  const k = a.match(/^神戸市(.+?区)/); if (k) return '神戸市' + k[1]; // 神戸市は区で分ける
  const m = a.match(/^(.+?郡)/) || a.match(/^(.+?市)/);
  return m ? m[1] : '';
}

function clmDeliCity_() {
  const c = CacheService.getScriptCache(), hit = c.get('clm_city_v1');
  if (hit) return JSON.parse(hit);
  const v = SpreadsheetApp.openById(CLM_DELI_ID).getSheets()[0].getDataRange().getDisplayValues();
  const h = v[0], ic = h.indexOf('得意先CD'), ia = h.indexOf('住所'), out = {};
  v.slice(1).forEach(r => { const cd = String(r[ic]).replace(/\.0$/, ''); if (cd && r[ia]) out[cd] = clmCity_(r[ia]); });
  try { c.put('clm_city_v1', JSON.stringify(out), 21600); } catch (e) {}
  return out;
}

/** 得意先の一覧（デリの全コース。コースごと・回る順） */
function clmCustRows_() {
  const v = SpreadsheetApp.openById(CLM_INFO_ID).getSheets()[0].getDataRange().getDisplayValues(), h = v[0], ix = k => h.indexOf(k), first = {};
  const rows = v.slice(1).filter(r => r[ix('顧客名')]).map((r, i) => ({ c: r[ix('コース')], o: Number(r[ix('順番')]) || 9999, cd: r[ix('得意先CD')], n: r[ix('顧客名')], y: r[ix('よみ')], ad: r[ix('住所')], tel: r[ix('電話')], pr: r[ix('主な商品と単価')], avg: r[ix('平均食数')], nd: r[ix('注文のあった日数')], dd: r[ix('調べた日数')], i: i }));
  rows.forEach(r => { if (!(r.c in first)) first[r.c] = r.i; });
  return rows.sort((a, b) => first[a.c] - first[b.c] || a.o - b.o);
}

function clmInfo_() {
  const out = {};
  try { clmCustRows_().forEach(r => { if (!out[r.n]) out[r.n] = r; }); } catch (e) {}
  return out;
}

function clmCourseArea_() {
  const c = CacheService.getScriptCache(), hit = c.get('clm_carea_v1');
  if (hit) return JSON.parse(hit);
  const out = {};
  try {
    const v = SpreadsheetApp.openById(prop_('SPECIAL_ID')).getSheetByName('得意先マスタ').getDataRange().getValues(), h = v[0];
    const cc = h.indexOf('配送コース'), co = h.indexOf('営業所'), cnt = {};
    v.slice(1).forEach(r => { if (r[cc] && r[co]) { const k = String(r[cc]); cnt[k] = cnt[k] || {}; cnt[k][r[co]] = (cnt[k][r[co]] || 0) + 1; } });
    Object.keys(cnt).forEach(k => { out[k] = Object.keys(cnt[k]).sort((a, b) => cnt[k][b] - cnt[k][a])[0]; });
  } catch (e) {}
  try { c.put('clm_carea_v1', JSON.stringify(out), 21600); } catch (e) {}
  return out;
}

function clmAreaOf_(course, carea) {
  carea = carea || clmCourseArea_();
  const raw = String(course || ''), nk = raw.normalize('NFKC'), base = nk.replace(/\((夕|土|日|土夕|日夕)\)/g, '');
  if (/IHI/i.test(nk)) return 'IHI';
  if (/日鉄/.test(nk)) return '日鉄';
  const tries = [raw, nk, base, base.replace(/コース$/, '')];
  for (const t of tries) {
    if (carea[t]) return carea[t];
    let c = ''; try { c = normCourse_(t); } catch (e) {}
    if (c && carea[c]) return carea[c];
  }
  return /\((土|日)/.test(nk) ? '土日祝' : '';
}

/** 画面を開いたときの情報：自分・得意先の一覧（担当営業つき）・選択肢 */
function clmInit(code) {
  const me = clmMe_(code), city = clmDeliCity_(), amap = clmAreaMap_(), carea = clmCourseArea_();
  const cust = clmCustRows_().map(r => {
    const ci = clmCity_(r.ad) || city[String(r.cd).split('-')[0]] || '';
    return { n: r.n, y: r.y, c: r.c, cd: r.cd, city: ci, eig: amap[ci] || '', area: clmAreaOf_(r.c, carea) || 'その他', ad: r.ad, tel: r.tel, pr: r.pr, avg: r.avg, nd: r.nd, dd: r.dd };
  });
  return { me: { name: me.name, role: me.role, area: me.area, all: eigyoSeeAll_(me), mfg: mfgCan_(me) }, cust: cust, sales: clmSales_(), cats: CLM_CATS, acts: CLM_ACTS, live: prop_('CLM_LIVE') === '1', takers: clmTakers_(), gen: CLM_GEN, causes: CLM_MISS_CAUSES, mfgSteps: MFG_STEPS, mfgOpts: MFG_OPTS };
}

/** 事務所などで電話を受ける人の名前（「クレーム受付の人」の表と、担当者表の事務所の人） */
function clmTakers_() {
  const v = clmSheet_(CLM_TAKER, ['名前']).getDataRange().getDisplayValues().slice(1).map(r => String(r[0]).trim()).filter(Boolean);
  return v.concat(roleHolders_('事務所').map(s => s.name)).filter((n, i, a) => a.indexOf(n) === i && !/テスト/.test(n));
}

function clmRows_() {
  const sh = clmSheet_(CLM_SHEET, CLM_HEAD), v = sh.getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; }).filter(o => o['番号']);
}

function clmLogs_() {
  const v = clmSheet_(CLM_LOG, ['番号', '日時', 'だれ', '内容']).getDataRange().getDisplayValues().slice(1), m = {};
  v.forEach(r => { (m[r[0]] = m[r[0]] || []).push({ t: r[1], w: r[2], x: r[3] }); });
  return m;
}

function clmMembers_(o) {
  const list = staffList_(), pick = n => list.filter(s => s.name === n);
  let out = [].concat(pick(o['営業対応']), roleHolders_('営業責任者'), roleHolders_('報告'), roleHolders_('社長'), pick(o['入れた人'])); // 2026-12-15 勝江さん：クレーム・配送ミスも社長に知らせる
  if (o['エリア']) out = out.concat(roleHolders_('エリア長', o['エリア'])); // 2026-12-14 勝江さん：全部のクレームで担当のエリア長にも届く
  if (o['種類'] === '製造クレーム') out = out.concat(roleHolders_('工場長')); // 製造クレームは必ず工場長にも
  const seen = {}; return out.filter(s => !/テスト/.test(s.name) && !seen[s.name] && (seen[s.name] = 1));
}

function clmGenOpen_(o) { const g = o['現物の所在']; return !!g && g !== '現物なし' && g !== '保管・終わり'; }

function clmCanSee_(me, o) {
  if (eigyoSeeAll_(me) || o['営業対応'] === me.name || o['入れた人'] === me.name) return true;
  if ((hasRole_(me, '工場長') || hasRole_(me, '製造')) && o['種類'] === '製造クレーム') return true;
  if ((hasRole_(me, 'エリア長') || hasRole_(me, '班長')) && !!o['エリア'] && areaOk_(me, o['エリア'])) return true; // 2026-12-14 全部のクレーム
  if (o['催促'] && hasRole_(me, '事務所')) return true; // 2026-12-15 10分たっても未確認のものは事務所も見て、エリア長に電話で確かめる
  if (o['催促2'] && ['エリア長', '班長', '事務所'].some(r => hasRole_(me, r))) return true; // 15分たっても未確認のものは周りも見て確認できる
  return false;
}

/** 「確認した」を押せる人（2026-12-14 勝江さん：だれか1人が押したら全部の知らせが止まる） */
function clmCanOk_(me, o) {
  if (o['営業対応'] === me.name) return true;
  return clmCanSee_(me, o) && ['エリア長', '班長', '事務所', '報告', '営業責任者', '社長'].some(r => hasRole_(me, r));
}

function clmUrl_(s) {
  const base = prop_('CLM_URL') || (APP_URL + '?page=kujo');
  return base + (base.indexOf('?') >= 0 ? '&' : '?') + (s && s.code ? 'k=' + encodeURIComponent(s.code) : '');
}

/** 2026-12-15 勝江さんだけ：担当者の表で名前に「勝江」を含む人がちょうど1人のときだけ、その人のスマホのアプリに直接送る。同じ文は10分に1回 */
function clmMeName_() {
  const m = staffList_().filter(x => x && /勝江/.test(String(x.name || '')));
  return m.length === 1 ? m[0].name : '';
}
function clmMeOnly_(s, head, rest) {
  const me = clmMeName_(); if (!me) return 0;
  const body = '（本来は ' + (s && s.name ? s.name : '') + ' さん宛）\n' + rest;
  const key = 'CLMME_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, head + '\n' + rest, Utilities.Charset.UTF_8));
  const cache = CacheService.getScriptCache();
  if (cache.get(key)) return 0;
  cache.put(key, '1', 600);
  try { return pushTo_(me, head, body, ''); } catch (e) { return 0; }
}

function clmPush_(s, text) {
  const lines = String(text).split('\n'), head = lines[0], rest = lines.slice(1).join('\n');
  // 2026-12-15 16:53 勝江さん「開始っていうまでは、通知が回るのを全部止めといて」→ CLM_LIVE が 1 でない間は、だれにも（勝江さんにも）送らない。開始のときは CLM_LIVE を 1 にする
  if (prop_('CLM_LIVE') !== '1') { if (prop_('CLM_ME_ONLY') === '1') clmMeOnly_(s, head, rest); return; } // 2026-12-15 勝江さん「必要な通知が俺だけに通るように」→ CLM_ME_ONLY が 1 の間は勝江さんのスマホのアプリにだけ（ライン・メールは使わない）
  if (false) {
    roleHolders_('報告').forEach(r => {
      if (r.line && prop_('LINE_TOKEN')) { try { linePush_(r.line, '【クレーム試運転・本来は ' + s.name + ' さん宛】\n' + text + '\n\n開く：' + clmUrl_(r)); } catch (e) {} }
      try { pushTo_(r.name, head, '（試運転・本来は ' + s.name + ' さん宛）\n' + rest, clmUrl_(r)); } catch (e) {}
    });
    return;
  }
  msnPush_(s, text + '\n\n開く：' + clmUrl_(s));
  try { pushTo_(s.name, head, rest, clmUrl_(s)); } catch (e) {} // スマホを直接鳴らす
}

function clmNotify_(o, actor, text) {
  clmMembers_(o).filter(s => s.name !== actor).forEach(s => clmPush_(s, text));
}

function clmLog_(no, who, text) { clmSheet_(CLM_LOG, ['番号', '日時', 'だれ', '内容']).appendRow([no, now_(), who, text]); }

/** クレームを入れる */
function clmSave(code, d) {
  const me = clmMe_(code); d = d || {};
  const kind = String(d.kind || ''); if (!CLM_CATS[kind]) throw new Error('種類を選んでください');
  const cat = String(d.cat || ''); if (CLM_CATS[kind].indexOf(cat) < 0) throw new Error('内容を選んでください');
  const cust = String(d.cust || '').trim(); if (!cust) throw new Error('得意先を選んでください');
  const detail = String(d.detail || '').trim().slice(0, 1000); if (!detail) throw new Error('くわしい内容を書いてください');
  const eig = String(d.eig || ''); if (clmSales_().indexOf(eig) < 0) throw new Error('担当の営業を選んでください');
  const taker = String(d.taker || '').trim().slice(0, 30); if (hasRole_(me, '事務所') && !taker) throw new Error('受けた人を選んでください');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let o;
  try {
    const sh = clmSheet_(CLM_SHEET, CLM_HEAD), rows = clmRows_();
    const no = rows.reduce((m, r) => Math.max(m, Number(r['番号']) || 0), 0) + 1;
    o = { '番号': no, '発生日時': now_(), '種類': kind, '営業対応': eig, '企業名': cust, '得意先CD': String(d.cd || ''), 'コース': String(d.course || ''), 'エリア': String(d.area || ''),
      '内容': cat, '内容詳細': detail, '入れた人': me.name, '状態': '未確認', '確認日時': '', 'とった対応': '', '結果': '', '完了日時': '', '催促': '', '受けた人': taker, '現物の所在': CLM_GEN.indexOf(String(d.gen || '')) >= 0 ? String(d.gen) : '', '現物の係': String(d.genWho || '').slice(0, 30), '現物催促': '', '現物リンク': '', '写真': '' };
    o['写真'] = clmPhotos_(no, cust, d.photos).join(',');
    sh.appendRow(CLM_HEAD.map(k => o[k]));
    clmLog_(no, me.name, '入れた：' + kind + '・' + cat + '（担当 ' + eig + '）');
  } finally { lock.releaseLock(); }
  const head = '【緊急・クレーム発生】' + o['企業名'] + '\n' + kind + '・' + cat + '\n担当：' + eig + '\n' + detail + '\n（入れた人：' + me.name + (taker ? '／受けた人：' + taker : '') + '）' + (o['現物の所在'] ? '\n現物：' + o['現物の所在'] + (o['現物の係'] ? '（' + o['現物の係'] + '）' : '') : '');
  // 2026-12-15 勝江さん（帰りの音声「1番でいこう」）：配送ミスの知らせは、エリア長あての文の最後に、押した人への最初の一言の見本を足す
  const firstWord = kind === '配送ミス' ? '\n▶ 押した人へ最初の一言：「押してくれてありがとう、すぐ動けるわ」（叱るのは隠したときだけ）' : '';
  clmMembers_(o).filter(s => s.name !== me.name).forEach(s => clmPush_(s, head + (firstWord && hasRole_(s, 'エリア長') ? firstWord : '')));
  return { no: o['番号'] };
}

/** 写真を「クレーム写真」フォルダーに保存して、ファイルIDを返す（リンクを知っている人は見られる形） */
function clmPhotos_(no, cust, photos) {
  photos = (photos || []).filter(p => p && p.b64).slice(0, 5);
  if (!photos.length) return [];
  const p = PropertiesService.getScriptProperties();
  let fid = p.getProperty('CLM_PHOTO_FOLDER'), folder = null;
  try { if (fid) folder = DriveApp.getFolderById(fid); } catch (e) {}
  if (!folder) {
    const parent = DriveApp.getFolderById(CLM_PHOTO_PARENT), it = parent.getFoldersByName('クレーム写真');
    folder = it.hasNext() ? it.next() : parent.createFolder('クレーム写真');
    p.setProperty('CLM_PHOTO_FOLDER', folder.getId());
  }
  const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  return photos.map((ph, i) => {
    const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(ph.b64), 'image/jpeg', 'クレーム' + no + '_' + String(cust).slice(0, 20) + '_' + stamp + '_' + (i + 1) + '.jpg'));
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return f.getId();
  });
}

/** あとから写真を足す（案件を見られる人なら誰でも） */
function clmAddPhoto(code, no, photos) {
  const me = clmMe_(code);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let o, ids;
  try {
    o = clmRows_().find(r => String(r['番号']) === String(no));
    if (!o || !clmCanSee_(me, o)) throw new Error('案件が見つかりません');
    ids = clmPhotos_(o['番号'], o['企業名'], photos);
    if (!ids.length) throw new Error('写真を選んでください');
    const cur = String(o['写真'] || '').split(',').filter(Boolean).concat(ids);
    clmSheet_(CLM_SHEET, CLM_HEAD).getRange(o._row, CLM_HEAD.indexOf('写真') + 1).setValue(cur.join(','));
    clmLog_(o['番号'], me.name, '写真を足した（' + ids.length + '枚）');
  } finally { lock.releaseLock(); }
  clmNotify_(o, me.name, '【クレーム 番号' + o['番号'] + '】' + o['企業名'] + '\n' + me.name + '：写真を' + ids.length + '枚足しました');
  return true;
}

/** 一覧（自分が見られる分だけ） */
function clmList(code) {
  const me = clmMe_(code), logs = clmLogs_(), mfg = mfgMap_(), can = mfgCan_(me);
  return clmRows_().filter(o => clmCanSee_(me, o)).reverse().map(o => { const x = {}; CLM_HEAD.forEach(k => x[k] = o[k]); x.log = logs[o['番号']] || []; x.mine = o['営業対応'] === me.name; x.canOk = clmCanOk_(me, o); if (o['種類'] === '製造クレーム') { x.mfg = mfgView_(mfg[o['番号']]); x.mfgCan = can; } return x; });
}

/** 担当の操作（ok=確認した／act=対応を選ぶ／mid=途中の報告／done=対応した）と、関係者のひとこと（cm） */
function clmAct(code, no, kind, text, who, extra) {
  const me = clmMe_(code); text = String(text || '').trim().slice(0, 1000);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let o, msg;
  try {
    o = clmRows_().find(r => String(r['番号']) === String(no));
    if (!o || !clmCanSee_(me, o)) throw new Error('案件が見つかりません');
    if (o['状態'] === '完了' && kind !== 'gen' && kind !== 'cm') throw new Error('この案件はもう完了しています');
    const sh = clmSheet_(CLM_SHEET, CLM_HEAD), set = (k, v) => sh.getRange(o._row, CLM_HEAD.indexOf(k) + 1).setValue(v);
    const mine = o['営業対応'] === me.name;
    if (['act', 'done'].indexOf(kind) >= 0 && !mine) throw new Error('この操作は担当の ' + o['営業対応'] + ' さんだけができます');
    if (kind === 'ok' && !clmCanOk_(me, o)) throw new Error('この案件の「確認した」は押せません');
    if (kind === 'ok') { if (o['状態'] !== '未確認') throw new Error('もうほかの人が確認しました'); set('状態', '確認済み'); set('確認日時', now_()); msg = '確認しました' + (mine ? '' : '（担当の ' + o['営業対応'] + ' さんの代わり）'); }
    else if (kind === 'act') { if (CLM_ACTS.indexOf(text) < 0) throw new Error('対応を選んでください'); if (o['状態'] === '未確認') set('確認日時', now_()); set('状態', '対応中'); set('とった対応', o['とった対応'] ? o['とった対応'] + '・' + text : text); msg = '対応：' + text; }
    else if (kind === 'gen') { if (CLM_GEN.indexOf(text) < 0) throw new Error('現物の所在を選んでください'); set('現物の所在', text); const w = String(who || '').trim().slice(0, 30); if (w) set('現物の係', w); o['現物の所在'] = text; msg = '現物：' + text + (w ? '（' + w + '）' : ''); }
    else if (kind === 'mid' || kind === 'cm') { if (!text) throw new Error('書く内容を入れてください'); msg = (kind === 'mid' ? '途中の報告：' : '') + text; }
    else if (kind === 'done') { if (!text) throw new Error('結果を書いてください');
      if (o['種類'] === '配送ミス') { // 2026-12-15 台本2番：配送ミスは原因と次から防ぐ一手が無いと閉じられない
        const x = extra || {}, cause = String(x.cause || ''), prev = String(x.prev || '').trim().slice(0, 500);
        if (CLM_MISS_CAUSES.indexOf(cause) < 0) throw new Error('ミスの原因を押してください');
        if (!prev) throw new Error('次から防ぐ一手を書いてください');
        set('原因', cause); set('再発防止', prev); text += '\n原因：' + cause + '\n次から防ぐ一手：' + prev;
      } set('状態', '完了'); set('結果', text); set('完了日時', now_()); msg = '対応した（完了）：' + text; }
    else throw new Error('使えない操作です');
    clmLog_(o['番号'], me.name, msg);
  } finally { lock.releaseLock(); }
  if (kind === 'done' && o['種類'] === '配送ミス') { try { clmMissTally_(); } catch (e) { console.log('clmMissTally_ ' + e); } }
  clmNotify_(o, me.name, '【クレーム 番号' + o['番号'] + '】' + o['企業名'] + '\n' + me.name + '：' + msg);
  return true;
}

/** 1分ごと：未確認のクレームの知らせ（2026-12-14 勝江さんの決定。午前は12時までが勝負なので、フォローに入る早さが大事）
 *  ・入れた時刻（＝発覚した時刻）から10分：担当（営業・その営業所のエリア長）にもう一度＋同じ営業所の班長
 *  ・15分：ほかの営業所のエリア長全員・勝江さん（報告）・事務所に「〇〇のエリア長の〇〇さんが確認できていません。周りからも確認してください」
 *  ・だれか1人が「確認した」を押したら、状態が「確認済み」になり全部止まる */
/** 2026-12-15 勝江さん「未確認や札が無いときはすぐ終わる形に」：グーグルの自動の仕事の上限（1日6時間）を超えないように。
 * 急ぎ（未確認のクレーム・配送ミスの一報待ち・事務所の処理中）が無く、表の行数も変わっていなければ、すぐ終わる。
 * ただし5分に1回は必ず全部を見る（現物の催促や、行数の変わらない書き換えを取りこぼさないため） */
function clmRemind() {
  const P = PropertiesService.getScriptProperties(), fp = clmFp_();
  if (P.getProperty('CLM_IDLE') === '1' && P.getProperty('CLM_FP') === fp && new Date().getMinutes() % 5 !== 0) return;
  clmRemindFull_();
  P.setProperty('CLM_FP', clmFp_());
  P.setProperty('CLM_IDLE', clmBusy_() ? '0' : '1');
}
/** 表の行数の目印（クレーム記録・事務所の処理中・申請一覧） */
function clmFp_() {
  const ss = ss_();
  return [CLM_SHEET, JIMU_SHEET, SHEET_NAME].map(n => { const s = ss.getSheetByName(n); return s ? s.getLastRow() : 0; }).join(',');
}
/** 急ぎがあるか：24時間以内の未確認クレーム・配送ミスの一報待ち・事務所の処理中で催促前のもの */
function clmBusy_() {
  const now = Date.now(), age = x => { const d = new Date(String(x || '').replace(/-/g, '/')); return isNaN(d) ? 1e15 : (now - d.getTime()) / 60000; };
  const rows = clmRows_();
  if (rows.some(o => o['状態'] === '未確認' && age(o['発生日時']) < 24 * 60 && (!o['催促'] || !o['催促2']))) return true;
  if (rows.some(o => o['種類'] === '配送ミス' && (o['状態'] === '未確認' || o['状態'] === '確認済み') && !o['催促3'] && age(o['発生日時']) < 24 * 60)) return true;
  return Object.values(jimuHolds_()).some(h => h['状態'] === '処理中' && !h['催促'] && age(h['受けた時刻']) < 24 * 60);
}
function clmRemindFull_() {
  try { clmGenRemind_(); } catch (e) { console.log('clmGenRemind_ ' + e); }
  try { mfgRemind_(); } catch (e) { console.log('mfgRemind_ ' + e); } // 2026-12-17 製造の調べの催促
  try { jimuRemind_(); } catch (e) { console.log('jimuRemind_ ' + e); } // 2026-12-15 事務所手帳
  try { shinkiRemind_(); } catch (e) { console.log('shinkiRemind_ ' + e); }
  try { clmMissMonthly_(); } catch (e) { console.log('clmMissMonthly_ ' + e); } // 2026-12-15 配送ミスの先月のまとめ（毎月1日の朝） // 2026-12-15 新規の申請の見回り（4時間・開始日前）
  const sh = clmSheet_(CLM_SHEET, CLM_HEAD), now = new Date(), list = staffList_();
  const uniq = a => { const seen = {}; return a.filter(s => s && !/テスト/.test(s.name) && !seen[s.name] && (seen[s.name] = 1)); };
  clmRows_().filter(o => o['状態'] === '未確認').forEach(o => {
    const t = new Date(String(o['発生日時']).replace(/-/g, '/'));
    if (isNaN(t)) return;
    const min = (now - t) / 60000, area = o['エリア'];
    const chiefs = area ? roleHolders_('エリア長', area) : [];
    const head = '【クレーム未確認】' + o['企業名'] + '（' + o['内容'] + '）';
    if (min >= CLM_REMIND_MIN && !o['催促']) {
      sh.getRange(o._row, CLM_HEAD.indexOf('催促') + 1).setValue(now_());
      clmLog_(o['番号'], '自動', CLM_REMIND_MIN + '分たっても未確認のため、担当にもう一度と事務所へ');
      const to = uniq(list.filter(s => s.name === o['営業対応']).concat(chiefs));
      to.forEach(s => clmPush_(s, head + '\n担当：' + o['営業対応'] + (chiefs.length ? '・' + chiefs.map(s => s.name).join('・') : '') + '\n' + CLM_REMIND_MIN + '分たっても「確認した」が押されていません。すぐ確認してください'));
      // 2026-12-15 勝江さん：1段目は班長ではなく事務所。事務所がエリア長に電話で確かめる（エリア長は午前中は運転中が多いため）
      const who1 = chiefs.length ? (area + 'のエリア長 ' + chiefs.map(s => s.name + 'さん').join('・')) : ('担当の ' + o['営業対応'] + 'さん');
      uniq(roleHolders_('事務所')).filter(s => !to.some(t => t.name === s.name)).forEach(s => clmPush_(s, '【電話で確認してください】' + who1 + 'が' + CLM_REMIND_MIN + '分たっても確認していません\n得意先：' + o['企業名'] + (o['コース'] ? '（' + o['コース'] + '）' : '') + '\nミス：' + o['種類'] + '・' + o['内容'] + (o['内容詳細'] ? '\n' + o['内容詳細'] : '') + '\n入れた人：' + o['入れた人'] + '\n電話でつかまえて「確認した」を押してもらうか、代わりに押してください'));
    }
    if (min >= CLM_REMIND2_MIN && min < 24 * 60 && !o['催促2']) { // 前からある古い未確認（テストなど）には出さない
      sh.getRange(o._row, CLM_HEAD.indexOf('催促2') + 1).setValue(now_());
      const who = chiefs.length ? (area + 'のエリア長の' + chiefs.map(s => s.name + 'さん').join('・')) : ('担当の' + o['営業対応'] + 'さん');
      clmLog_(o['番号'], '自動', CLM_REMIND2_MIN + '分たっても未確認のため、ほかのエリア長・勝江さんへ');
      const others = roleHolders_('エリア長').filter(s => !area || !areaOk_(s, area));
      const to = uniq(others.concat(roleHolders_('報告'))); // 2026-12-15 15分はほかのエリア長全員と勝江さん（事務所は10分で知らせ済み）
      to.forEach(s => clmPush_(s, head + '\n' + who + 'が確認できていません。周りからも確認してください\n（だれか1人が「確認した」を押せば止まります）'));
    }
  });  // 2026-12-15 勝江さん：配送ミスは、担当の営業が30分以内に得意先へ一報。「対応を選ぶ」（電話・訪問など）が押されていなければ催促
  clmRows_().filter(o => o['種類'] === '配送ミス' && (o['状態'] === '未確認' || o['状態'] === '確認済み') && !o['催促3']).forEach(o => {
    const t = new Date(String(o['発生日時']).replace(/-/g, '/'));
    if (isNaN(t)) return;
    const min = (now - t) / 60000;
    if (min < CLM_REMIND3_MIN || min >= 24 * 60) return;
    sh.getRange(o._row, CLM_HEAD.indexOf('催促3') + 1).setValue(now_());
    clmLog_(o['番号'], '自動', CLM_REMIND3_MIN + '分たっても得意先への一報（対応を選ぶ）が無いため、担当の営業・営業責任者・勝江さんへ');
    const to = uniq(list.filter(s => s.name === o['営業対応']).concat(roleHolders_('営業責任者'), roleHolders_('報告')));
    to.forEach(s => clmPush_(s, '【得意先への一報がまだ】' + o['企業名'] + '（配送ミス・' + o['内容'] + '）\n担当：' + o['営業対応'] + '\n' + CLM_REMIND3_MIN + '分たっても「対応を選ぶ」（電話・訪問など）が押されていません。すぐ得意先に連絡してください。担当が外回りで出られないときは、営業責任者が代わりに一報してください'));
  });
}

/** 見回りを1分ごとにする（1回だけ動かす。2026-12-14） */
function clmRemindEveryMinute() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'clmRemind').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('clmRemind').timeBased().everyMinutes(1).create();
  return ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'clmRemind').length;
}

/** 配送員に送る現物のリンクを作る（エリア長・担当・管理者）。合言葉なしで、この案件の現物だけを動かせる */
function clmGenLink(code, no) {
  const me = clmMe_(code);
  const o = clmRows_().find(r => String(r['番号']) === String(no));
  if (!o || !clmCanSee_(me, o)) throw new Error('案件が見つかりません');
  let t = o['現物リンク'];
  if (!t) { t = Utilities.getUuid().replace(/-/g, '').slice(0, 16); clmSheet_(CLM_SHEET, CLM_HEAD).getRange(o._row, CLM_HEAD.indexOf('現物リンク') + 1).setValue(t); }
  const base = prop_('CLM_URL') || (APP_URL + '?page=kujo');
  return { url: base + (base.indexOf('?') >= 0 ? '&' : '?') + 't=' + t, cust: o['企業名'], cat: o['内容'] };
}

function clmByToken_(t) {
  t = String(t || '').trim();
  const o = t && t.length >= 12 ? clmRows_().find(r => r['現物リンク'] === t) : null;
  if (!o) throw new Error('このリンクは使えません。エリア長にもう一度送ってもらってください');
  return o;
}

/** 配送員の名前（「配送員の名前」の表）。この案件のエリアの人を先に、ほかの人は後ろに */
function clmDrivers_(area) {
  const v = clmSheet_(CLM_DRV, ['名前', 'エリア']).getDataRange().getDisplayValues().slice(1).filter(r => String(r[0]).trim());
  const mine = [], other = [];
  v.forEach(r => { const n = String(r[0]).trim(), as = String(r[1]).split(/[・,、\s]+/); ((area && as.indexOf(area) >= 0) ? mine : other).push(n); });
  return { mine: [...new Set(mine)], other: [...new Set(other)].filter(n => mine.indexOf(n) < 0) };
}

function clmYmd_(v) {
  const m = String(v || '').normalize('NFKC').match(/(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}

/** 配送員の画面：案件のようすと現物の経過 */
function clmGenGet(t) {
  const o = clmByToken_(t), f = clmInfo_()[o['企業名']] || {};
  const log = (clmLogs_()[o['番号']] || []).filter(x => /^現物/.test(x.x) || /^入れた/.test(x.x));
  return { no: o['番号'], cust: o['企業名'], kind: o['種類'], cat: o['内容'], detail: o['内容詳細'], course: o['コース'], area: o['エリア'], ad: f.ad || '', tel: f.tel || '', gen: o['現物の所在'], who: o['現物の係'], arrive: clmYmd_(o['本社到着日']), done: CLM_GEN_DONE.indexOf(o['現物の所在']) >= 0, list: CLM_GEN.slice(0, 7), drv: clmDrivers_(o['エリア']), today: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'), eig: [...new Set(staffList_().filter(x => (hasRole_(x, '営業') || hasRole_(x, '営業責任者')) && !/^【/.test(x.name)).map(x => x.name))], log: log };
}

/** 配送員が現物の所在を動かす（合言葉なし・リンクのみ）。営業所に置いたときは本社に着く日も */
function clmGenSet(t, status, name, to, arrive) {
  status = String(status || ''); name = String(name || '').trim().slice(0, 20); to = String(to || '').trim().slice(0, 20); arrive = clmYmd_(arrive);
  if (CLM_GEN.slice(0, 7).indexOf(status) < 0) throw new Error('どれか押してください');
  if (!name) throw new Error('自分の名前を押してください');
  if (status === 'ほかの人に渡した' && !to) throw new Error('渡した相手の名前を入れてください');
  if ((status === '本社営業に渡した' || status === '営業の机に置いた') && !to) throw new Error('どの営業か選んでください');
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  if (status === '営業所に置いた' && !arrive) throw new Error('本社に着く日を選んでください');
  if (status === '営業所に置いた' && arrive < today) throw new Error('本社に着く日は今日か、これからの日を選んでください');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let o, msg;
  try {
    o = clmByToken_(t);
    const sh = clmSheet_(CLM_SHEET, CLM_HEAD), set = (k, v) => sh.getRange(o._row, CLM_HEAD.indexOf(k) + 1).setValue(v);
    const who = to ? name + '→' + to : name;
    set('現物の所在', status); set('現物の係', who); o['現物の所在'] = status;
    if (status === '営業所に置いた') { set('本社到着日', arrive.replace(/-/g, '/')); o['本社到着日'] = arrive; }
    const md = arrive ? Number(arrive.slice(5, 7)) + '月' + Number(arrive.slice(8, 10)) + '日' : '';
    msg = '現物：' + status + '（' + who + '）' + (status === '営業所に置いた' ? '　本社に着く日：' + md : '');
    clmLog_(o['番号'], name + '（配送）', msg);
  } finally { lock.releaseLock(); }
  clmNotify_(o, '', '【クレーム 番号' + o['番号'] + '】' + o['企業名'] + '\n' + name + '：' + msg + (CLM_GEN_DONE.indexOf(status) >= 0 ? '\n現物が届きました' : ''));
  return clmGenGet(t);
}

/** 現物が営業・営業の机・工場長に届くまで追いかける（clmRemind から5分ごとに呼ぶ）
 *  ・回収待ち：1時間たったら知らせ、そのあと1時間ごと
 *  ・現地で回収した／ほかの人に渡した：変わらないまま1時間ごと
 *  ・営業所に置いた：本社に着く日の朝10時から、届くまで1時間ごと
 *  知らせるのは朝8時〜夕方6時だけ。相手は担当営業とそのエリアのエリア長 */
function clmGenRemind_() {
  const now = new Date(), hh = Number(Utilities.formatDate(now, 'Asia/Tokyo', 'H'));
  if (hh < 8 || hh >= 18) return;
  const chase = [CLM_GEN[0], '現地で回収した（車の中）', '営業所に置いた', 'ほかの人に渡した'];
  const rows = clmRows_().filter(o => chase.indexOf(o['現物の所在']) >= 0);
  if (!rows.length) return;
  const sh = clmSheet_(CLM_SHEET, CLM_HEAD), logs = clmLogs_(), tm = x => { const d = new Date(String(x || '').replace(/-/g, '/')); return isNaN(d) ? 0 : d.getTime(); };
  const list = staffList_();
  rows.forEach(o => {
    const g = o['現物の所在'], gl = (logs[o['番号']] || []).filter(x => /^現物/.test(x.x));
    const changed = Math.max(tm(o['発生日時']), gl.length ? tm(gl[gl.length - 1].t) : 0), last = tm(o['現物催促']);
    let due, text;
    if (g === CLM_GEN[0]) {
      due = last > changed ? last + CLM_GEN_CHASE_MIN * 60000 : changed + CLM_GEN_REMIND_MIN * 60000;
      text = '現物がまだ先方にあります。回収する人を決めてください';
    } else if (g === '営業所に置いた') {
      const ar = clmYmd_(o['本社到着日']); const start = ar ? tm(ar + ' 10:00') : changed + CLM_GEN_CHASE_MIN * 60000;
      due = last > changed ? Math.max(start, last + CLM_GEN_CHASE_MIN * 60000) : start;
      text = '現物は営業所に置いたまま（本社に着く日：' + (ar ? Number(ar.slice(5, 7)) + '月' + Number(ar.slice(8, 10)) + '日' : '未入力') + '）。営業か工場長に届いたか確かめてください';
    } else {
      due = Math.max(changed, last) + CLM_GEN_CHASE_MIN * 60000;
      text = '現物：' + g + '（' + (o['現物の係'] || '') + '）のまま。営業か工場長に届くまで追いかけています';
    }
    if (now.getTime() < due) return;
    sh.getRange(o._row, CLM_HEAD.indexOf('現物催促') + 1).setValue(now_());
    clmLog_(o['番号'], '自動', '現物がまだ届いていないため知らせた（' + g + '）');
    const to = list.filter(s => s.name === o['営業対応']).concat(o['エリア'] ? roleHolders_('エリア長', o['エリア']) : []);
    to.forEach(s => clmPush_(s, '【現物がまだ届いていません】' + o['企業名'] + '（' + o['内容'] + '）\n' + text));
  });
}

/** 「クレーム担当の地域」の表を、フォローエリア設定（地図）の内容に書き直す。1回だけ手で実行 */
function clmAreaReset() {
  const sh = clmSheet_(CLM_AREA, ['市区町村', '営業']);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, CLM_AREA_DEFAULT.length, 2).setValues(CLM_AREA_DEFAULT);
  CacheService.getScriptCache().remove('clm_city_v1');
  Logger.log(JSON.stringify(clmAreaMap_()));
}

/** 「配送員の名前」の表を、最初の中身（配送シフトのコース担当）に書き直す。手で実行 */
function clmDrvReset() {
  const sh = clmSheet_(CLM_DRV, ['名前', 'エリア']);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, CLM_DRV_DEFAULT.length, 2).setValues(CLM_DRV_DEFAULT);
  Logger.log('配送員の名前：' + CLM_DRV_DEFAULT.length + '人');
}

/** 最初に1回だけ：表を作り、催促の自動の仕事（10分ごと）を入れる */
function clmSetup() {
  clmSheet_(CLM_SHEET, CLM_HEAD); clmSheet_(CLM_LOG, ['番号', '日時', 'だれ', '内容']); clmSheet_(CLM_AREA, ['市区町村', '営業']); clmSheet_(CLM_TAKER, ['名前']);
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'clmRemind')) ScriptApp.newTrigger('clmRemind').timeBased().everyMinutes(1).create();
  Logger.log(JSON.stringify(clmAreaMap_()));
}

/** 写真の保存ができるかの確かめ（小さな見本の写真を1枚保存して、すぐゴミ箱へ） */
function clmPhotoCheck() {
  const ids = clmPhotos_(0, '確かめ', [{ b64: '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDABALDA4MChAODQ4SERATGCgaGBYWGDEjJR0oOjM9PDkzODdASFxOQERXRTc4UG1RV19iZ2hnPk1xeXBkeFxlZ2P/2wBDARESEhgVGC8aGi9jQjhCY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2NjY2P/wAARCAAIAAgDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwDFoooryz7w/9k=' }]);
  const f = DriveApp.getFileById(ids[0]);
  Logger.log('保存できた：' + f.getName() + '／共有：' + f.getSharingAccess() + '／フォルダー：' + PropertiesService.getScriptProperties().getProperty('CLM_PHOTO_FOLDER'));
  f.setTrashed(true);
}

/* =====================================================================
 * スマホを直接鳴らす通知（2026-12-07 追加・チャットより）
 *  営業手帳（ギットハブのページ版）で「このスマホに通知を出す」を押した端末に、
 *  ラインを使わずに通知を出す。中身は送らず「鳴らす合図」だけ送り、
 *  スマホ側の受け取り役が pushNext で最新のお知らせを取りに来て表示する。
 *  鍵：スクリプトプロパティ VAPID_D（秘密・16進）と VAPID_PUB（公開）
 * ===================================================================== */
const PUSH_SHEET = 'スマホ通知';
const BN_0 = BigInt(0), BN_1 = BigInt(1), BN_2 = BigInt(2), BN_3 = BigInt(3), BN_4 = BigInt(4), BN_8 = BigInt(8); // 大きな数（この書き方でないと保存できない）
const PUSH_HEAD = ['名前', '端末の宛先', '登録日時', '最後に送った日時', '端末'];

function pushSheet_() { return clmSheet_(PUSH_SHEET, PUSH_HEAD); }

/** 画面から：このスマホを通知の宛先に登録する */
function pushSub(code, sub, ua) {
  const me = clmMe_(code);
  const ep = String((sub && sub.endpoint) || '');
  if (!/^https:\/\//.test(ep)) throw new Error('通知の登録ができませんでした');
  const sh = pushSheet_(), v = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][1] === ep) { sh.getRange(i + 1, 1, 1, 5).setValues([[me.name, ep, now_(), v[i][3], String(ua || '').slice(0, 120)]]); return { ok: true, name: me.name }; }
  sh.appendRow([me.name, ep, now_(), '', String(ua || '').slice(0, 120)]);
  return { ok: true, name: me.name };
}

/** 画面から：試しに自分のスマホを鳴らす */
function pushTest(code) {
  const me = clmMe_(code);
  const n = pushTo_(me.name, '通知のテスト', me.name + ' さんのスマホに届きました。クレームが入るとこのように鳴ります。', '');
  if (!n) throw new Error('このスマホがまだ登録されていません。「このスマホに通知を出す」を押してください');
  return n;
}

/** スマホの受け取り役から：この端末あての最新のお知らせ */
function pushNext(endpoint) {
  const v = pushSheet_().getDataRange().getDisplayValues();
  const row = v.slice(1).find(r => r[1] === String(endpoint || ''));
  if (!row) return null;
  const m = PropertiesService.getScriptProperties().getProperty('PUSHMSG_' + row[0]);
  return m ? JSON.parse(m) : { title: '花梨 営業手帳', body: '新しいお知らせがあります', url: '' };
}

/** 名前の人の登録済みスマホを全部鳴らす。鳴らした台数を返す */
function pushTo_(name, title, body, url) {
  const props = PropertiesService.getScriptProperties();
  const d = props.getProperty('VAPID_D'), pub = props.getProperty('VAPID_PUB');
  if (!d || !pub) return 0;
  props.setProperty('PUSHMSG_' + name, JSON.stringify({ title: title, body: String(body).slice(0, 300), url: url || '', t: now_() }));
  const sh = pushSheet_(), v = sh.getDataRange().getDisplayValues(), gone = [];
  let n = 0; const hasApp = v.some(r => r[0] === name && String(r[4]).indexOf('配送手帳アプリ') === 0);
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] !== name) continue;
    if (hasApp && String(v[i][4]).indexOf('配送手帳アプリ') !== 0) continue; // 2026-12-18 配送手帳アプリ（ウィジェット）が入っている人は、アプリだけを鳴らす（クロームと二重に鳴らさない）
    try {
      const ep = v[i][1], aud = ep.match(/^https:\/\/[^/]+/)[0];
      const jwt = vapidJwt_(aud, d);
      const r = UrlFetchApp.fetch(ep, { method: 'post', payload: '', muteHttpExceptions: true,
        headers: { TTL: '86400', Urgency: 'high', Authorization: 'vapid t=' + jwt + ', k=' + pub } });
      const c = r.getResponseCode();
      if (c === 404 || c === 410) gone.push(i + 1);
      else if (c < 300) { n++; sh.getRange(i + 1, 4).setValue(now_()); }
    } catch (e) {}
  }
  gone.reverse().forEach(r => sh.deleteRow(r));
  return n;
}

/** 一回だけ使う：通知の鍵を作ってしまう（秘密の鍵はグーグルの中から出さない）。公開の鍵を返す */
function pushMakeKeys() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('VAPID_D')) { Logger.log(props.getProperty('VAPID_PUB')); return props.getProperty('VAPID_PUB'); }
  let d = BN_0;
  while (d < BN_1 || d >= EC_N) {
    const seed = Utilities.newBlob(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Date.now()).getBytes();
    d = ecB2I_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed).map(x => x & 255));
  }
  const P = ecMul_(d, EC_G), pub = b64u_([4].concat(ecI2B_(P[0]), ecI2B_(P[1])).map(x => x > 127 ? x - 256 : x));
  props.setProperties({ VAPID_D: d.toString(16).padStart(64, '0'), VAPID_PUB: pub });
  Logger.log(pub);
  return pub;
}

// ---------- 署名（ES256：P-256 の楕円曲線。グーグルの道具に無いので自前） ----------
const EC_P = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
const EC_N = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
const EC_G = [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')];
function ecMod_(a, m) { const r = a % m; return r < BN_0 ? r + m : r; }
function ecInv_(a, m) { let [t, nt, r, nr] = [BN_0, BN_1, m, ecMod_(a, m)]; while (nr) { const q = r / nr; [t, nt] = [nt, t - q * nt]; [r, nr] = [nr, r - q * nr]; } return ecMod_(t, m); }
function ecDbl_(P) { // ヤコビ座標
  const [X, Y, Z] = P, p = EC_P; if (!Y) return [BN_0, BN_1, BN_0];
  const YY = Y * Y % p, S = BN_4 * X * YY % p, ZZ = Z * Z % p, M = BN_3 * (X - ZZ) * (X + ZZ) % p;
  const X3 = ecMod_(M * M - BN_2 * S, p), Y3 = ecMod_(M * (S - X3) - BN_8 * YY * YY, p), Z3 = BN_2 * Y * Z % p;
  return [X3, Y3, Z3];
}
function ecAdd_(P, Q) {
  const p = EC_P; if (!P[2]) return Q; if (!Q[2]) return P;
  const Z1Z1 = P[2] * P[2] % p, Z2Z2 = Q[2] * Q[2] % p;
  const U1 = P[0] * Z2Z2 % p, U2 = Q[0] * Z1Z1 % p, S1 = P[1] * Q[2] * Z2Z2 % p, S2 = Q[1] * P[2] * Z1Z1 % p;
  if (U1 === U2) return S1 === S2 ? ecDbl_(P) : [BN_0, BN_1, BN_0];
  const H = ecMod_(U2 - U1, p), R = ecMod_(S2 - S1, p), HH = H * H % p, HHH = H * HH % p, V = U1 * HH % p;
  const X3 = ecMod_(R * R - HHH - BN_2 * V, p), Y3 = ecMod_(R * (V - X3) - S1 * HHH, p), Z3 = P[2] * Q[2] % p * H % p;
  return [X3, Y3, Z3];
}
function ecMul_(k, G) {
  let R = [BN_0, BN_1, BN_0], A = [G[0], G[1], BN_1];
  while (k > BN_0) { if (k & BN_1) R = ecAdd_(R, A); A = ecDbl_(A); k >>= BN_1; }
  const zi = ecInv_(R[2], EC_P), zi2 = zi * zi % EC_P;
  return [R[0] * zi2 % EC_P, R[1] * zi2 % EC_P * zi % EC_P];
}
function ecB2I_(b) { return BigInt('0x' + (b.map(x => ((x & 255) + 256).toString(16).slice(1)).join('') || '0')); }
function ecI2B_(n) { const h = n.toString(16).padStart(64, '0'), o = []; for (let i = 0; i < 64; i += 2) o.push(parseInt(h.substr(i, 2), 16)); return o; }
/** 署名の本体：hash(bytes)→bytes, hmac(keyBytes, dataBytes)→bytes を渡す */
function ecSign_(msgBytes, dHex, hash, hmac) {
  const d = BigInt('0x' + dHex), h1 = hash(msgBytes).map(x => x & 255), e = ecB2I_(h1), x = ecI2B_(d), h1o = ecI2B_(e % EC_N);
  let V = new Array(32).fill(1), K = new Array(32).fill(0);
  K = hmac(K, V.concat([0], x, h1o)).map(b => b & 255); V = hmac(K, V).map(b => b & 255);
  K = hmac(K, V.concat([1], x, h1o)).map(b => b & 255); V = hmac(K, V).map(b => b & 255);
  for (;;) {
    V = hmac(K, V).map(b => b & 255); const k = ecB2I_(V);
    if (k >= BN_1 && k < EC_N) {
      const r = ecMul_(k, EC_G)[0] % EC_N; if (r) { const s = ecInv_(k, EC_N) * (e + r * d) % EC_N; if (s) return ecI2B_(r).concat(ecI2B_(s)); }
    }
    K = hmac(K, V.concat([0])).map(b => b & 255); V = hmac(K, V).map(b => b & 255);
  }
}
function b64u_(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ''); }
function vapidJwt_(aud, dHex) {
  const enc = s => b64u_(Utilities.newBlob(s).getBytes());
  const head = enc(JSON.stringify({ typ: 'JWT', alg: 'ES256' }));
  const body = enc(JSON.stringify({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'mailto:xxx@example.com' }));
  const input = head + '.' + body;
  const sb = s => s.map(x => x > 127 ? x - 256 : x);
  const sig = ecSign_(Utilities.newBlob(input).getBytes(),
    dHex,
    b => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sb(b)),
    (k, m) => Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, sb(m), sb(k)));
  return input + '.' + b64u_(sb(sig));
}



/* ===== 競合を見かけた（2026-12-10 追加）=====
 * 配送員さんのホームの「競合を見かけた」ボタンで入った分（表「配送員さんのホーム（アプリ）」のシート「競合の見かけ」）を、
 * 毎日 夕方17時半ごろ、担当の営業さんにまとめて知らせる。KYOGO_LIVE が 1 でない間は試運転で、勝江さん（役割「報告」）にだけ届く。
 * 担当の営業が空（たつの・相生など）の分は営業責任者へ。知らせた行は「知らせた」の列に時刻を書く。 */
var KYOGO_BOOK = 'DRIVE_ID_HIDDEN';
var KYOGO_APP = 'https://katsue-king.github.io/shinki-torihiki/';
function kyogoDaily(dry) {
  const sh = SpreadsheetApp.openById(KYOGO_BOOK).getSheetByName('競合の見かけ');
  if (!sh || sh.getLastRow() < 2) return dry ? '今日の分はありません' : 0;
  if (sh.getRange(1, 14).getValue() !== '知らせた') sh.getRange(1, 14).setValue('知らせた');
  const v = sh.getRange(1, 1, sh.getLastRow(), 14).getDisplayValues(), h = v[0], c = n => h.indexOf(n);
  const iT = c('日時'), iWho = c('見かけた人'), iB = c('弁当屋'), iK = c('だいたいの食数'), iCo = c('会社名'), iCity = c('市'), iTan = c('担当の営業'), iMap = c('地図');
  const groups = {}, rows = [];
  for (let r = 1; r < v.length; r++) {
    if (v[r][13] || !v[r][iT]) continue;
    const to = clmSalesName_(v[r][iTan]) || '';
    (groups[to] = groups[to] || []).push(v[r]); rows.push(r + 1);
  }
  if (!rows.length) return dry ? '今日の分はありません' : 0;
  const out = [];
  Object.keys(groups).forEach(to => {
    const list = groups[to];
    const text = '【競合を見かけた】' + list.length + '件（配送員さんから）\n' + list.map(x =>
      '・' + x[iB] + '（' + x[iK] + '）' + (x[iCity] ? x[iCity] : '場所不明') + (x[iCo] ? '　' + x[iCo] : '') +
      '\n　' + x[iT].slice(5) + '　' + (x[iWho] || '名前なし') + (x[iMap] ? '\n　地図：' + x[iMap] : '')).join('\n') +
      '\n\n配送員さんは声をかけていません。行けそうなら営業をお願いします。';
    const targets = to ? staffList_().filter(s => s.name === to) : roleHolders_('営業責任者');
    out.push((to || '担当なし→営業責任者') + '\n' + text);
    if (dry) return;
    targets.forEach(s => kyogoPush_(s, text));
  });
  if (!dry) rows.forEach(r => sh.getRange(r, 14).setValue(now_()));
  return dry ? out.join('\n\n') : rows.length;
}
function kyogoPush_(s, text) {
  const head = text.split('\n')[0], rest = text.split('\n').slice(1).join('\n');
  if (prop_('KYOGO_LIVE') !== '1') { // 勝江さんの決定（2026-12-10）：勝江さんにだけ届ける。営業に回すかは勝江さんが決める。回すときは KYOGO_LIVE を 1 に
    roleHolders_('報告').forEach(r => {
      if (r.line && prop_('LINE_TOKEN')) { try { linePush_(r.line, '【競合・担当は ' + s.name + ' さん（まだ営業には送っていません）】\n' + text); } catch (e) {} }
      try { pushTo_(r.name, head, '（担当は ' + s.name + ' さん・営業には未送信）\n' + rest, KYOGO_APP); } catch (e) {}
    });
    return;
  }
  msnPush_(s, text);
  try { pushTo_(s.name, head, rest, KYOGO_APP); } catch (e) {}
}
/** 送らずに今日の知らせの文を見る（エディタで実行して、実行ログを見る） */
function kyogoPreview() { console.log(kyogoDaily(true)); }
/** 一回だけ実行：毎日17時半ごろの自動の知らせを入れる（前のがあれば入れ直す） */
function kyogoSetup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'kyogoDaily').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('kyogoDaily').timeBased().atHour(17).nearMinute(30).everyDays(1).inTimezone('Asia/Tokyo').create();
  console.log('入れました：毎日17時半ごろ kyogoDaily');
}


/* ===== イン・アウト（増えた・減った）の集計（2026-12-10 勝江さんの頼み。柴本さんの「新規得意先リスト」の考え方を取り込み、解約まで入れた） =====
 * イン＝申請一覧（取引開始日・申請者・基本個数・単価_セット・前取引メーカー）。アウト＝シート「解約記録」（ストップ処理届の一覧から）。
 * 見られるのは勝江さん（役割「報告」）だけ。ほかの人にも出すときは、スクリプトプロパティ INOUT_VIEWERS に名前を「、」区切りで書く。
 * 粗利は「原価＝単価の40％」（勝江さんの決定）＝売上の60％。 */
API_FNS.push('inoutData');
API_FNS.push('inoutCanSee');
/** 営業手帳のはじめの画面に「イン・アウト」のボタンを出してよい人か（2026-12-10） */
function inoutCanSee(code) { try { return !!inoutCan_(eigyoMe_(code)); } catch (e) { return false; } }
const INOUT_OUT_SHEET = '解約記録';
const INOUT_OUT_HEAD = ['報告日', '企業名', '得意先CD', 'コース', '食数', '単価', '切替業者', 'ストップ原因', '原因の詳細', '最終納品日', '報告者', '取り込み日時'];
function inoutCan_(me) {
  const extra = String(prop_('INOUT_VIEWERS') || '').split(/[、,\s]+/).filter(Boolean);
  return hasRole_(me, '報告'); // イン・アウトは勝江さん（報告）だけ（2026-12-17 勝江さんの指示）。前は INOUT_VIEWERS の人も見られた
}
function inoutNum_(v) { const m = String(v == null ? '' : v).normalize('NFKC').replace(/,/g, '').match(/\d+(\.\d+)?/); return m ? Number(m[0]) : 0; }
function inoutDay_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  const m = String(v || '').normalize('NFKC').match(/(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
function inoutRival_(v) {
  const s = String(v || '').normalize('NFKC').trim();
  if (!s || /^(なし|無し|ー|-)$/.test(s)) return 'なし';
  if (/秀勝|ひでかつ|ヒデカツ/.test(s)) return 'ひでかつ';
  if (/谷口/.test(s)) return '谷口給食';
  if (/はやし|ハヤシ/.test(s)) return '仕出しはやし';
  if (/アサヒ/.test(s)) return 'アサヒ食品';
  if (/朝日/.test(s)) return '朝日給食';
  if (/自弁/.test(s)) return '自弁';
  if (/未定|不明/.test(s)) return '不明';
  return s;
}
function inoutTanto_(v) {
  const s = String(v || '').normalize('NFKC').replace(/[（）()]/g, ' ');
  for (const k of [['本多', '本多'], ['本田', '本多'], ['安藤', '安藤'], ['廣澤', '廣澤'], ['広沢', '廣澤'], ['廣沢', '廣澤'], ['福田', '福田'], ['星川', '星川']]) if (s.indexOf(k[0]) >= 0) return k[1];
  return s.replace(/紙|・|営業部長|印/g, '').trim() || '不明';
}
function inoutOutSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(INOUT_OUT_SHEET);
  if (!sh) { sh = ss.insertSheet(INOUT_OUT_SHEET); sh.getRange(1, 1, 1, INOUT_OUT_HEAD.length).setValues([INOUT_OUT_HEAD]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
/** 勝江さんだけ：イン・アウトの元の行と、月・競合・担当・理由ごとのまとめ */
function inoutData(code) {
  const me = eigyoMe_(code);
  if (!inoutCan_(me)) throw new Error('この画面は勝江さんだけが見られます');
  const ins = [], outs = [];
  const sh = ss_().getSheetByName(SHEET_NAME), v = sh.getDataRange().getValues(), h = v[0].map(String), c = n => h.indexOf(n);
  for (let r = 1; r < v.length; r++) {
    const x = v[r], name = String(x[c('得意先名')] || '').trim();
    if (!name || /テスト/.test(name + x[c('申請者')]) || String(x[c('登録状況')]).indexOf('差し戻し') >= 0) continue;
    const day = inoutDay_(x[c('取引開始日')]); if (!day) continue;
    const raw = String(x[c('基本個数')] || '').normalize('NFKC'), price = inoutNum_(x[c('単価_セット')]);
    let meals = inoutNum_(raw), sales = meals * price;
    const nm = raw.match(/並\D*(\d+)/), ob = raw.match(/大\D*(\d+)/);
    if (nm && ob) sales = Number(nm[1]) * price + Number(ob[1]) * (price + 50); // 並と大の内訳があるときは大を+50円（柴本さんの表の共栄実業に合わせた）
    ins.push({ day: day, tanto: inoutTanto_(x[c('申請者')]), name: name, rival: inoutRival_(x[c('前取引メーカー')]), price: price, meals: meals, sales: sales, gross: Math.round(sales * 0.6), course: String(x[c('昼食_納品コース')] || ''), state: String(x[c('登録状況')] || ''), no: String(x[c('受付番号')] || '') });
  }
  const ov = inoutOutSheet_().getDataRange().getValues(), oh = ov[0].map(String), oc = n => oh.indexOf(n), seenOut = {};
  inoutStopCopy_().forEach(rw => ov.push(rw.concat(['ドライブの写し'])));   // 毎夕の仕分けがドライブに置く「ストップ処理届一覧_写し」も足す（同じものは1つに）
  for (let r = 1; r < ov.length; r++) {
    const x = ov[r], name = String(x[oc('企業名')] || '').trim(); if (!name) continue;
    const day = inoutDay_(x[oc('最終納品日')]) || inoutDay_(x[oc('報告日')]);
    const okey = name.normalize('NFKC').replace(/\s/g, '') + '|' + day; if (seenOut[okey]) continue; seenOut[okey] = 1;
    const price = inoutNum_(x[oc('単価')]), meals = inoutNum_(x[oc('食数')]), sales = price * meals;
    outs.push({ day: day, tanto: inoutTanto_(x[oc('報告者')]), name: name, rival: inoutRival_(x[oc('切替業者')]), price: price, meals: meals, sales: sales, gross: Math.round(sales * 0.6), course: String(x[oc('コース')] || ''), reason: String(x[oc('ストップ原因')] || '').trim() || '不明', detail: String(x[oc('原因の詳細')] || '') });
  }
  return { me: me.name, at: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'M/d HH:mm'), ins: ins, outs: outs, rate: 0.6 };
}
/** 一度だけ実行：柴本さんの表にあって申請一覧に無い7件を足す（勝江さんの決定 2026-12-10）。同じ得意先名があれば足さない */
function inoutImportShibamoto() {
  const sh = ss_().getSheetByName(SHEET_NAME), v = sh.getDataRange().getValues(), h = v[0].map(String);
  const have = v.slice(1).map(r => String(r[h.indexOf('得意先名')] || '').normalize('NFKC').replace(/\s|㈱|\(株\)|株式会社|\(有\)|有限会社/g, ''));
  const rows = [
    ['表-001', '2026/11/02', '廣澤 智', '㈱GMJ', '', '', '8', '450', 'エース'],
    ['表-002', '2026/12/01', '本多 泰成', '㈱MPS', '', '', '3', '480', 'ヒデカツ'],
    ['表-003', '2026/12/01', '福田 和彦', '甲谷工業', '', '', '6', '500', '現場'],
    ['表-004', '2026/12/01', '安藤 重一', '㈱テキスタイル来住', '', '', '6', '490', '谷口'],
    ['表-005', '2026/12/01', '安藤 重一', '㈱清浄野菜普及研究所', '', '', '50', '500', 'かどや'],
    ['表-006', '2026/12/11', '安藤 重一', '林 株式会社', '', '', '30', '550', 'はやし'],
    ['表-007', '2026/12/08', '廣澤 智', '東芝　佐藤', '加古川市八幡町中西条739', '三木コース', '1', '500', 'なし']
  ];
  let n = 0;
  rows.forEach(a => {
    const key = a[3].normalize('NFKC').replace(/\s|㈱|\(株\)|株式会社|\(有\)|有限会社/g, '');
    if (have.indexOf(key) >= 0) return;
    const row = h.map(() => '');
    const set = (k, val) => { const i = h.indexOf(k); if (i >= 0) row[i] = val; };
    set('受付番号', a[0]); set('受付日時', new Date()); set('登録状況', '登録済'); set('申請者', a[2]); set('得意先名', a[3]); set('納品先住所', a[4]);
    set('取引開始日', a[1]); set('昼食_納品コース', a[5]); set('基本個数', a[6]); set('単価_セット', a[7]); set('前取引メーカー', a[8]);
    set('事務所メモ', '柴本さんの新規得意先リストから取り込み（2026-12-10 勝江さんの決定）。申請書は無い');
    sh.appendRow(row); n++;
  });
  console.log('足した件数：' + n);
}
/** 一度だけ実行：ストップ処理届の一覧（会社パソコン C:\\scan\\ストップ処理届）の5件を「解約記録」に入れる。同じ企業名・最終納品日があれば足さない */
function inoutImportStops() {
  const sh = inoutOutSheet_(), v = sh.getDataRange().getDisplayValues();
  const have = v.slice(1).map(r => r[1] + '|' + inoutDay_(r[9]));
  const rows = [
    ['2026-10-22', 'イノウエプラスチック', '4950', '花田', '20', '550', '不明', '献立マンネリ', 'あきが来てしまった', '2026-11-20', '本多'],
    ['2026-11-05', '東亜貨物', '5202', '加東', '3', '490', 'なし', 'その他', '食べる人がいなくなった（弁当はおいしかった）', '2026-11-06', '本多泰成'],
    ['2026-11-19', '井上建材', '2265', 'ダイセル', '2', '550', '未定', 'その他', '以前からソースが多いと言っていたが変わらなかった', '2026-11-20', '本多泰成'],
    ['2026-11-13', '日鉄電磁', '2778', '飾磨', '15', '490', '谷口', '他社ダンピング', '谷口が特別食を付けるとのことで終了', '2026-11-30', '広沢智'],
    ['2026-11-12', '大東化学（株）第1・第2工場', "'4804・4828", '本陣北', '2', '500', 'なし', 'その他', '食べる人がいなくなった', '2026-11-13', '本多泰成']
  ];
  let n = 0;
  rows.forEach(a => { if (have.indexOf(a[1] + '|' + inoutDay_(a[9])) >= 0) return; sh.appendRow(a.concat([Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')])); n++; });
  console.log('入れた件数：' + n);
}
/** 確かめ用：勝江さんの合言葉で集計を出し、柴本さんの表と同じ得意先の数を並べる（送らない） */
function inoutCheck() {
  const me = roleHolders_('報告')[0]; const d = inoutData(me.code);
  console.log('イン ' + d.ins.length + '件：' + d.ins.map(x => x.day + ' ' + x.tanto + ' ' + x.name + ' ' + x.rival + ' ' + x.meals + '食 ' + x.sales + '円').join(' ／ '));
  console.log('アウト ' + d.outs.length + '件：' + d.outs.map(x => x.day + ' ' + x.tanto + ' ' + x.name + ' ' + x.rival + ' ' + x.reason + ' ' + x.meals + '食 ' + x.sales + '円').join(' ／ '));
}

/** 毎夕の「申請書とストップ処理届の仕分け」が相棒_報告箱に置く「ストップ処理届一覧_写し」（会社パソコンの一覧のCSVの写し）の一番新しいものを、解約記録と同じ並びの行にして返す */
function inoutStopCopy_() {
  try {
    const it = DriveApp.searchFiles("title contains 'ストップ処理届一覧_写し' and trashed = false");
    let best = null;
    while (it.hasNext()) { const f = it.next(); if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f; }
    if (!best) return [];
    const v = Utilities.parseCsv(best.getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, ''));
    const h = v[0], c = n => h.indexOf(n);
    return v.slice(1).filter(r => r[c('企業名')]).map(r => INOUT_OUT_HEAD.slice(0, 11).map(k => c(k) >= 0 ? r[c(k)] : ''));
  } catch (e) { console.log('ストップ処理届の写しが読めない：' + e); return []; }
}


/* =====================================================================
 * 差し戻しをアプリの中で知らせる（2026-12-11 勝江さんの指示・チャットより）
 *  営業手帳を開いたとき・スマホが鳴ったときに、まだ見ていない差し戻しを返す。
 *  画面は赤い全面の知らせと音で出し、「見ました」を押すと myRejectSeen で消える。
 *  見たかどうかはスクリプトプロパティ REJSEEN_名前 に「受付番号|理由」で残す（同じ申請が2回目に差し戻されてもまた出る）
 * ===================================================================== */
function rejSeen_(name) { try { return JSON.parse(prop_('REJSEEN_' + name) || '[]'); } catch (e) { return []; } }
function myRejects(code) {
  const me = staffByCode_(code);
  const sh = sheet_(), v = sh.getDataRange().getDisplayValues(), h = v[0] || [];
  const c = k => h.indexOf(k), seen = rejSeen_(me.name), out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (r[c('申請者')] !== me.name || r[c('登録状況')] !== '差し戻し') continue;
    const no = String(r[c('受付番号')]).replace(/^'/, ''), reason = String(r[c('差し戻し理由')] || '');
    if (seen.indexOf(no + '|' + reason) >= 0) continue;
    out.push({ no: no, name: r[c('得意先名')] || '', reason: reason, key: no + '|' + reason });
  }
  return out;
}
function myRejectSeen(code, key) {
  const me = staffByCode_(code), s = rejSeen_(me.name);
  if (s.indexOf(String(key)) < 0) s.push(String(key));
  PropertiesService.getScriptProperties().setProperty('REJSEEN_' + me.name, JSON.stringify(s.slice(-200)));
  return true;
}
API_FNS.push('myRejects', 'myRejectSeen');

/** 調べるだけ（書き込みなし）：ミッションの営業所→コースの並びと、（夕）を昼に入れた数（2026-12-11 勝江さんの指摘の確認用） */
function msnCourseCheck() {
  ANNAI_CACHE_.c = null;
  const all = annaiCust_(), by = {};
  all.forEach(x => { (by[x.course] = by[x.course] || []).push(x); });
  const lines = msnAreas_().map(a => a.area + '（' + a.count + '件）：' + a.courses.map(k => k + ' ' + by[k].length + (by[k].some(x => x.yuu) ? '（夕' + by[k].filter(x => x.yuu).length + '）' : '')).join('、'));
  console.log('コースの数 ' + Object.keys(by).length + ' / 得意先 ' + all.length + '\n' + lines.join('\n'));
}

/** 班長を担当者の表に入れる（1回だけ動かす。2026-12-14 勝江さんの決定：班編成20260201.xlsx の班長＝本社の島津班長・田中班長。喜田さんは本社のエリア長としてもう入っている） */
function clmAddHancho() {
  const sh = ss_().getSheetByName('担当者'), v = sh.getDataRange().getDisplayValues();
  const have = v.map(r => String(r[0]).replace(/\s/g, ''));
  const add = [['島津 恵子', '班長', '本社'], ['田中 節子', '班長', '本社']].filter(a => have.indexOf(a[0].replace(/\s/g, '')) < 0);
  const code = () => Utilities.getUuid().replace(/[^a-z0-9]/g, '').slice(0, 6);
  add.forEach(a => sh.appendRow([a[0], code(), a[1], a[2], '', '有効']));
  return add.map(a => a[0]).join('・') || 'もう入っていた';
}


/** 1回だけ：星川航輝さんの合言葉の申し込みを承認する（2026-12-14 勝江さん「申請は通していいからすすめて」。確認画面の承認と同じく「有効」を空欄にする） */
function approveHoshikawa1214() {
  const S = staffRaw_();
  const r = S.rows.filter(x => x.name.replace(/\s/g, '') === '星川航輝' && x.st === '申請中')[0];
  if (!r) { Logger.log('申請中の星川さんが見つかりません'); return; }
  S.sh.getRange(r.row, 6).setValue('');
  Logger.log(r.row + '行 ' + r.name + '（' + r.role + '）を使えるようにしました');
}


/** 2026-12-15 16:55 勝江さんの指示「開始っていうまで通知を全部止めて」：クレームの知らせの本番の印 CLM_LIVE を消して、今の値をログに出す */
function clmStopAll() {
  const p = PropertiesService.getScriptProperties();
  Logger.log('止める前の CLM_LIVE=' + JSON.stringify(p.getProperty('CLM_LIVE')));
  p.deleteProperty('CLM_LIVE');
  Logger.log('止めた後の CLM_LIVE=' + JSON.stringify(p.getProperty('CLM_LIVE')));
  Logger.log('時間で動く仕事：' + ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction()).join('、'));
}


/**
 * 新規取引の申請の見回り（2026-12-15 17:35 勝江さんの決定。穴を埋める台本の1番・3番）
 * - 各段で、その段に入ってから4時間動きが無ければ、その段の担当の人と勝江さん（報告）に知らせる。差し戻しのまま4時間なら申請した人・営業責任者・勝江さん
 * - 取引開始日の前日になってもデリ登録が済んでいなければ、事務所と勝江さんに必ず知らせる
 * - 月〜土の8時〜17時だけ。1つの申請・1つの段につき1回だけ（表「新規の催促」）。開始（CLM_LIVE が 1）までは、だれにも送らない
 */
const SHINKI_REM_SHEET = '新規の催促', SHINKI_REM_HEAD = ['受付番号', '段', '送った時刻'];
const SHINKI_STOP_H = 4;
const SHINKI_SINCE = { '営業責任者確認待ち': '受付日時', 'エリア長承認待ち': '営業責任者確認', '事務所確認待ち': 'エリア長承認', 'デリ登録待ち': '事務所確認', '差し戻し': '差し戻し理由' };
function shinkiTime_(v) {
  if (v && typeof v.getTime === 'function') return isNaN(v.getTime()) ? null : new Date(v.getTime());
  const m = String(v || '').match(/(\d{4})\/(\d{1,2})\/(\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0)) : null;
}
function shinkiWorkHour_(d) { return d.getDay() !== 0 && d.getHours() >= 8 && d.getHours() < 17; }
/** clmRemindFull_ から呼ぶ。15分に1回だけ動く */
function shinkiRemind_(force) {
  const P = PropertiesService.getScriptProperties(), now = new Date();
  if (!force && Number(P.getProperty('SHINKI_LAST') || 0) > now.getTime() - 15 * 60000) return [];
  P.setProperty('SHINKI_LAST', String(now.getTime()));
  if (!force && !shinkiWorkHour_(now)) return []; // 試し（force）は時間外でも中身を見る
  const live = prop_('CLM_LIVE') === '1';
  const rs = clmSheet_(SHINKI_REM_SHEET, SHINKI_REM_HEAD), done = {};
  rs.getDataRange().getDisplayValues().slice(1).forEach(r => done[r[0] + '|' + r[1]] = 1);
  const sh = sheet_(); if (sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues(), h = v[0], c = k => h.indexOf(k);
  const out = [], tomorrow = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
  const send = (no, step, who, title, body) => {
    out.push(no + ' ' + step + ' → ' + who.map(s => s.name).join('・'));
    if (!live) { // 開始前は表にも残さない（開始した日に、止まっているものがちゃんと知らされるように）
      if (prop_('CLM_ME_ONLY') !== '1' || force) return; // 2026-12-15 勝江さんだけ：1件・1段につき1回、勝江さんのスマホのアプリにだけ（別の控え SHINKI_ME_DONE に残す）
      let me = {}; try { me = JSON.parse(P.getProperty('SHINKI_ME_DONE') || '{}'); } catch (e) {}
      if (me[no + '|' + step]) return; me[no + '|' + step] = 1; P.setProperty('SHINKI_ME_DONE', JSON.stringify(me));
      clmMeOnly_({ name: who.map(s => s.name).join('・') }, title, body);
      return;
    }
    rs.appendRow([no, step, now_()]); done[no + '|' + step] = 1;
    const seen = {};
    who.filter(s => s && !/テスト/.test(s.name) && !seen[s.name] && (seen[s.name] = 1)).forEach(s => {
      let n = 0; try { n = pushTo_(s.name, title, body); } catch (e) {}
      if (!n) { try { notify_(s, title, body); } catch (e) {} }
    });
  };
  v.slice(1).forEach(r => {
    const no = String(r[c('受付番号')] || ''), st = String(r[c('登録状況')] || ''), name = String(r[c('得意先名')] || '');
    if (!no || /テスト/.test(name + r[c('申請者')])) return;
    const area = String(r[c('エリア')] || ''), info = '受付番号 ' + no + '\n得意先名 ' + name + '\nエリア ' + (area || '-') + '\n申請者 ' + r[c('申請者')];
    const start = shinkiTime_(r[c('取引開始日')]);
    if (start && st !== '登録済' && st !== '差し戻し' && start <= tomorrow && !done[no + '|開始日前']) {
      send(no, '開始日前', roleHolders_('事務所').concat(roleHolders_('報告')), '【急ぎ・取引開始が明日まで】' + name, info + '\n取引開始日 ' + Utilities.formatDate(start, 'Asia/Tokyo', 'M月d日') + '\nいまは「' + st + '」です。初回の納品に間に合うよう、デリステーションへの登録まで進めてください');
    }
    const sinceCol = SHINKI_SINCE[st]; if (!sinceCol) return;
    const since = shinkiTime_(r[c(sinceCol)]); if (!since) return;
    if ((now - since) / 3600000 < SHINKI_STOP_H || done[no + '|' + st]) return;
    if (st === '差し戻し') {
      const ap = staffList_().filter(s => s.name === r[c('申請者')]);
      send(no, st, ap.concat(roleHolders_('営業責任者'), roleHolders_('報告')), '【差し戻しのまま】' + name, info + '\n差し戻してから' + SHINKI_STOP_H + '時間、出し直しがありません。営業手帳を開いて、直して出し直してください\n' + r[c('差し戻し理由')]);
    } else {
      const f = FLOW[st];
      let to = roleHolders_(f.role, f.role === 'エリア長' ? area : '');
      if (!to.length) to = roleHolders_(f.role);
      send(no, st, to.concat(roleHolders_('報告')), '【止まっています】' + name + '：' + st, info + '\nこの段に入ってから' + SHINKI_STOP_H + '時間、動きがありません。「' + f.btn + '」まで進めてください');
    }
  });
  return out;
}
/** 試し：いま知らせる対象を出す（開始前はだれにも送らない） */
function shinkiRemindTest() {
  Logger.log('CLM_LIVE=' + prop_('CLM_LIVE') + '（1でなければ送らない）');
  const out = shinkiRemind_(true); Logger.log(out.join('\n') || '知らせる対象なし'); return out;
}

/** 配送ミスの原因と次から防ぐ一手（2026-12-15 穴を埋める台本2番。立案者：クロード、決めた人：勝江さん「穴を順番に埋める」）
 *  ・配送ミスを「対応した」で閉じるとき、原因（ボタン）と次から防ぐ一手を必ず書く（clmAct の done）
 *  ・表「配送ミス集計」に、月ごとのコース×原因の件数を作り直す（閉じるたびと、毎月1日）
 *  ・毎月1日の朝8時すぎに、先月のまとめを勝江さん（報告）へ。開始（CLM_LIVE）前は送らない */
const CLM_MISS_SHEET = '配送ミス集計';
function clmMissYm_(x) { const d = new Date(String(x || '').replace(/-/g, '/')); return isNaN(d) ? '' : Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM'); }
function clmMissRows_() { return clmRows_().filter(o => o['種類'] === '配送ミス' && !/テスト/.test(o['企業名'])); }
function clmMissTally_() {
  const rows = clmMissRows_(), months = {};
  rows.forEach(o => { const ym = clmMissYm_(o['発生日時']); if (ym) (months[ym] = months[ym] || []).push(o); });
  const cols = CLM_MISS_CAUSES.concat(['原因まだ']), out = [];
  const sum = m => Object.keys(m).reduce((a, k) => a + m[k], 0);
  Object.keys(months).sort().reverse().forEach(ym => {
    const list = months[ym], by = {};
    list.forEach(o => { const c = o['コース'] || '（コースなし）', k = o['原因'] || '原因まだ'; by[c] = by[c] || {}; by[c][k] = (by[c][k] || 0) + 1; });
    out.push([ym + '　配送ミス ' + list.length + '件'].concat(cols.map(() => ''), ['']));
    out.push(['コース'].concat(cols, ['合計']));
    Object.keys(by).sort((a, b) => sum(by[b]) - sum(by[a])).forEach(c => out.push([c].concat(cols.map(k => by[c][k] || ''), [sum(by[c])])));
    out.push(['合計'].concat(cols.map(k => list.filter(o => (o['原因'] || '原因まだ') === k).length || ''), [list.length]));
    out.push(new Array(cols.length + 2).fill(''));
  });
  const ss = ss_(), sh = ss.getSheetByName(CLM_MISS_SHEET) || ss.insertSheet(CLM_MISS_SHEET);
  sh.clearContents();
  if (out.length) sh.getRange(1, 1, out.length, cols.length + 2).setValues(out);
  return { months: Object.keys(months).length, rows: rows.length };
}
function clmMissMonthly_(force) {
  const now = new Date();
  if (!force && (now.getDate() !== 1 || now.getHours() < 8)) return '';
  const ym = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth() - 1, 1), 'Asia/Tokyo', 'yyyy-MM');
  const P = PropertiesService.getScriptProperties();
  if (!force && P.getProperty('CLM_MISS_SENT') === ym) return '';
  clmMissTally_();
  const list = clmMissRows_().filter(o => clmMissYm_(o['発生日時']) === ym);
  const top = f => { const m = {}; list.forEach(o => { const k = f(o); m[k] = (m[k] || 0) + 1; }); return Object.keys(m).sort((a, b) => m[b] - m[a]).slice(0, 3).map(k => k + ' ' + m[k] + '件').join('・'); };
  const prevs = list.filter(o => o['再発防止']).slice(-10).map(o => '・' + (o['コース'] || '') + '　' + o['再発防止']);
  const text = '【配送ミスの先月のまとめ】' + ym + '\n全部で ' + list.length + '件' +
    (list.length ? '\n多いコース：' + top(o => o['コース'] || '（コースなし）') + '\n多い原因：' + top(o => o['原因'] || '原因まだ') + (prevs.length ? '\n次から防ぐ一手：\n' + prevs.join('\n') : '') : '') +
    '\nくわしくは表「' + CLM_MISS_SHEET + '」';
  if (force || prop_('CLM_LIVE') !== '1') return text; // 試し・開始前は送らず、送った印も付けない
  roleHolders_('報告').filter(s => !/テスト/.test(s.name)).forEach(s => clmPush_(s, text));
  P.setProperty('CLM_MISS_SENT', ym);
  return text;
}
/** 試し：集計の表を作り直し、先月のまとめの文をログに出す（送らない） */
function clmMissTallyTest() { Logger.log(JSON.stringify(clmMissTally_())); Logger.log(clmMissMonthly_(true)); }

/** 2026-12-16 勝江さんの決定（12/15 20:40）：試しの間は知らせを勝江さんのスマホのアプリにだけ。CLM_ME_ONLY を 1 にして、勝江さんの名前が1人に決まるかを返す */
function clmMeOnlyOn() {
  PropertiesService.getScriptProperties().setProperty('CLM_ME_ONLY', '1');
  const r = { CLM_LIVE: prop_('CLM_LIVE'), CLM_ME_ONLY: prop_('CLM_ME_ONLY'), me: clmMeName_(), push: staffList_().filter(x => /勝江/.test(String(x.name || ''))).map(x => x.name) };
  Logger.log(JSON.stringify(r)); return r;
}

/** 2026-12-16 確かめ：CLM_ME_ONLY で勝江さんのスマホのアプリにだけ届くか（1通だけ） */
function clmMeOnlyTest() {
  const r = clmMeOnly_({ name: 'テストのエリア長' }, '【試し】知らせの切り替えの確かめ', '勝江さんのスマホのアプリにだけ届く形になりました（12月16日 7時20分に入れました）。これは試しです。' + '（' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'H:mm:ss') + '）');
  Logger.log('送った数：' + r); return r;
}

/** 2026-12-16 確かめ：スマホ通知の表に登録された名前と台数（見るだけ） */
function pushNamesCheck() {
  const v = pushSheet_().getDataRange().getDisplayValues(); const o = {};
  v.slice(1).forEach(r => { o[r[0]] = (o[r[0]] || 0) + 1; });
  Logger.log(JSON.stringify({ head: v[0], names: o })); return o;
}

/** 2026-12-16 勝江さんの営業手帳のリンク（スマホで開いて「このスマホに通知を出す」を押してもらう用） */
function clmMeLink() {
  const s = staffList_().filter(x => /勝江/.test(String(x.name || '')))[0];
  const u = clmUrl_(s); Logger.log(u); return u;
}

/** 2026-12-16 確かめ（送らない）：配送ミスのとき、エリア長あての文にだけ最初の一言が付くか */
function clmFirstWordTest() {
  const kind = '配送ミス', head = '【緊急・クレーム発生】試し\n配送ミス・数の間違い';
  const firstWord = kind === '配送ミス' ? '\n▶ 押した人へ最初の一言：「押してくれてありがとう、すぐ動けるわ」（叱るのは隠したときだけ）' : '';
  const L = staffList_();
  const cho = L.filter(s => hasRole_(s, 'エリア長')).slice(0, 2), other = L.filter(s => !hasRole_(s, 'エリア長')).slice(0, 1);
  cho.concat(other).forEach(s => Logger.log(s.name + '：' + (head + (firstWord && hasRole_(s, 'エリア長') ? firstWord : '')).replace(/\n/g, ' / ')));
}


/* ===== 配送員さんのスマホを鳴らす（2026-12-16 勝江さん「配送員さんにも通知を出す仕組みを作る」） =====
   配送手帳（配送員さんのホーム）が、本人の名前と印（HAISOU_PUSH_KEY で作った印）を付けたリンクで「花梨 配送の知らせ」を開く。
   ここでは印が合っているかだけを確かめて、スマホ通知の表に「配送:名前」で登録する。
   HAISOU_LIVE が 1 になるまでは、テストの名前と勝江さんにしか送らない（勝江さんが「開始」と言うまで） */
function haisouSig_(name) {
  const key = prop_('HAISOU_PUSH_KEY'); if (!key) throw new Error('準備ができていません');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(String(name), key, Utilities.Charset.UTF_8)).slice(0, 22);
}
function haisouOk_(name, tok) {
  name = String(name || '').trim();
  if (!name || String(tok || '') !== haisouSig_(name)) throw new Error('このリンクは使えません。配送手帳から開き直してください');
  return name;
}
/** 花梨 配送の知らせから：このスマホを登録する */
function pushSubHaisou(name, tok, sub, ua) {
  name = haisouOk_(name, tok);
  const ep = String((sub && sub.endpoint) || '');
  if (!/^https:\/\//.test(ep)) throw new Error('登録できませんでした');
  const who = '配送:' + name, sh = pushSheet_(), v = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][1] === ep) { sh.getRange(i + 1, 1, 1, 5).setValues([[who, ep, now_(), v[i][3], String(ua || '').slice(0, 120)]]); return { ok: true }; }
  sh.appendRow([who, ep, now_(), '', String(ua || '').slice(0, 120)]);
  return { ok: true };
}
/** 花梨 配送の知らせから：試しに自分のスマホを鳴らす */
function pushTestHaisou(name, tok) {
  name = haisouOk_(name, tok);
  const n = pushTo_('配送:' + name, '花梨 配送の知らせ（試し）', name + ' さんのスマホに届きました。知らせが来るとこのように鳴ります', '');
  if (!n) throw new Error('まだ登録されていません。ボタンをもう一度押してください');
  return n;
}
/** 配送員さんに送る（ほかの仕組みから呼ぶ）。開始前はテストの名前と勝江さんだけ */
function haisouPush_(name, title, body, url) {
  if (prop_('HAISOU_LIVE') !== '1' && !/テスト|勝江/.test(String(name))) return 0;
  // 2026-12-18 配送手帳のウィジェット（スマホのホーム画面）にも出すため、知らせを表「配送の知らせ」に残す（勝江さん「ウィジェットにしたい」）
  try { const ss = ss_(); let sh = ss.getSheetByName('配送の知らせ'); if (!sh) { sh = ss.insertSheet('配送の知らせ'); sh.appendRow(['日時', '名前', '題', '中身', 'リンク']); sh.setFrozenRows(1); }
    sh.appendRow([new Date(), String(name), String(title), String(body).slice(0, 300), String(url || '')]); } catch (e) { console.error('配送の知らせの記録: ' + e); }
  return pushTo_('配送:' + name, title, body, url || '');
}


/* ===== 酒気帯び「有」・朝の健康チェックの異常を、そのエリアのエリア長へ知らせる（2026-12-16 勝江さん指示） =====
   5分ごとに keihoWatch が、日報と健康管理チェックの「新しい行」だけを読む（元の表には書かない）。
   ・日報：酒気帯びの有無が「有」→ 運転者のエリアのエリア長へ
   ・健康管理チェック：発熱（体温37.5以上・発熱「あり」）、症状あり、アルコール異常 → その営業所のエリア長へ
   ・エリア長がまだ配送の知らせに入っていない（例：三田の勝目さん）ときは、勝江さんにだけ届き、「まだ届いていない」と書く。入った日から自動で届く
   ・勝江さんには、いつも控えが届く。記録は「警報の記録」シートに残す */
const KEIHO_NIPPO_ID = 'DRIVE_ID_HIDDEN', KEIHO_HEALTH_ID = 'DRIVE_ID_HIDDEN';
const KEIHO_LOG = '警報の記録', KEIHO_LOG_HEAD = ['日時', '種類', 'エリア', '名前', '内容', 'エリア長（届いた台数）', '勝江さんへ'];
function keiho_sur_(s) { return String(s || '').replace(/　/g, ' ').trim().split(/\s+/)[0]; }
function keiho_areas_(name, course) {
  const nm = String(name || '').replace(/[\s　]+/g, ''); let areas = [];
  try {
    const sh = ss_().getSheetByName(CLM_DRV);
    if (sh && nm) {
      let best = null;
      sh.getDataRange().getDisplayValues().slice(1).forEach(r => { const k = String(r[0] || '').replace(/[\s　]+/g, ''); if (k && (nm.indexOf(k) === 0 || k.indexOf(nm) === 0) && (!best || k.length > best.k.length)) best = { k: k, a: r[1] }; });
      if (best) areas = String(best.a || '').split(/[・,、\s]+/).filter(Boolean);
    }
  } catch (e) {}
  if (!areas.length && course) { const a = areaOfCourse(course); if (a) areas = [a]; }
  return areas;
}
function keiho_pushNames_(re) {
  const set = {}; pushSheet_().getDataRange().getDisplayValues().slice(1).forEach(r => { if (re.test(String(r[0]))) set[String(r[0]).slice(3)] = 1; });
  return Object.keys(set);
}
/** 1件を送る。dry が true なら送らず、だれに届く形かだけ返す */
function keiho_send_(kind, areas, who, detail, dry) {
  const title = '【緊急】' + kind + '（' + (areas.join('・') || 'エリア不明') + '）';
  const body = who + '：' + detail + '。エリア長は本人に確認してください';
  const seen = {}, chiefs = [];
  areas.forEach(a => roleHolders_('エリア長', a).forEach(s => { if (!seen[s.name]) { seen[s.name] = 1; chiefs.push(s); } }));
  const res = chiefs.map(s => {
    const names = keiho_pushNames_(new RegExp('^配送:' + keiho_sur_(s.name)));
    if (!names.length) return s.name + '：まだアプリに入っていない';
    let n = 0; if (!dry) names.forEach(nm => { n += pushTo_('配送:' + nm, title, body, ''); });
    return s.name + '：' + (dry ? '登録あり' : (n ? n + '台に届いた' : '届かなかった'));
  });
  const note = chiefs.length ? '［エリア長］' + res.join('、') : '［エリア長が分かりません。コースの担当を確かめてください］';
  let k = 0; if (!dry) keiho_pushNames_(/^配送:(テスト|勝江)/).forEach(nm => { k += pushTo_('配送:' + nm, title, body + '\n' + note, ''); });
  if (!dry) { try { clmSheet_(KEIHO_LOG, KEIHO_LOG_HEAD).appendRow([now_(), kind, areas.join('・'), who, detail, res.join('、') || '（エリア長なし）', k + '台']); } catch (e) {} }
  return { title: title, body: body, note: note, res: res };
}
function keiho_nippo_(r) {
  const x = String(r[10] || '').trim(); if (!x || /^無/.test(x) || !/有/.test(x)) return null;
  const t = String(r[0] || '').slice(11, 16), name = String(r[2] || '').trim(), course = String(r[3] || '').trim();
  return { kind: '酒気帯び「有」', areas: keiho_areas_(name, course), who: name + 'さん（' + course + '）', detail: '日報（' + t + '）で酒気帯び「' + x + '」' };
}
function keiho_health_(r) {
  const nm = [2, 3, 4, 5, 6].map(i => String(r[i] || '').trim()).filter(Boolean)[0] || '（名前なし）';
  const temp = parseFloat(String(r[13] || '').replace(/[^0-9.]/g, '')), fever = (temp >= 37.5) || (String(r[10] || '').trim() && !/^なし/.test(String(r[10]).trim()));
  const sym = [[7, '黄疸'], [8, '下痢'], [9, '嘔吐'], [11, '手指の傷・化膿'], [12, '同居の家族に症状']].filter(p => String(r[p[0]] || '').trim() && !/^なし/.test(String(r[p[0]]).trim())).map(p => p[1]);
  const alc = String(r[14] || '').trim() && !/^基準値内/.test(String(r[14]).trim());
  if (!fever && !sym.length && !alc) return null;
  const area = ({ '日本製鉄': '日鉄' })[String(r[1] || '').trim()] || String(r[1] || '').trim();
  const parts = []; if (fever) parts.push('発熱（体温' + (isNaN(temp) ? '不明' : temp) + '）'); if (sym.length) parts.push('症状あり：' + sym.join('・')); if (alc) parts.push('アルコール異常');
  return { kind: fever ? '朝の健康チェックで発熱' : (alc ? '朝の健康チェックでアルコール異常' : '朝の健康チェックで体調の異常'), areas: area ? [area] : [], who: nm + 'さん', detail: String(r[0] || '').slice(11, 16) + ' ' + parts.join('、') + (String(r[15] || '').trim() ? '（連絡：' + String(r[15]).trim().slice(0, 60) + '）' : '') };
}
/** 新しい行だけ読んで知らせる。prop は最後に見た行。最初の1回は今の最後の行を覚えるだけ（昔の分は送らない） */
function keihoWatch() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    [['NIPPO', KEIHO_NIPPO_ID, keiho_nippo_, 14], ['HEALTH', KEIHO_HEALTH_ID, keiho_health_, 16]].forEach(c => {
      const sh = SpreadsheetApp.openById(c[1]).getSheetByName('フォームの回答 1'), last = sh.getLastRow(), key = 'KEIHO_ROW_' + c[0], prev = Number(props.getProperty(key) || 0);
      if (!prev) { props.setProperty(key, String(last)); return; }
      for (let row = prev + 1; row <= Math.min(last, prev + 200); row++) {
        const a = c[2](sh.getRange(row, 1, 1, c[3]).getDisplayValues()[0]);
        if (a) { try { keiho_send_(a.kind, a.areas, a.who, a.detail, false); } catch (e) { Logger.log('知らせ失敗 ' + c[0] + ' ' + row + ' ' + e); return; } }
        props.setProperty(key, String(row));
      }
    });
  } finally { lock.releaseLock(); }
}
/** 一回だけ動かす：5分ごとの見張りを入れ直す（今の最後の行から見始める） */
function keihoInstall() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'keihoWatch').forEach(t => ScriptApp.deleteTrigger(t));
  const p = PropertiesService.getScriptProperties(); p.deleteProperty('KEIHO_ROW_NIPPO'); p.deleteProperty('KEIHO_ROW_HEALTH');
  ScriptApp.newTrigger('keihoWatch').timeBased().everyMinutes(5).create();
  keihoWatch(); Logger.log('見張りを入れた：' + p.getProperty('KEIHO_ROW_NIPPO') + ' / ' + p.getProperty('KEIHO_ROW_HEALTH'));
}
/** 調べるだけ（送らない）：今日の日報と健康管理チェックで、知らせが出る行と、だれに届く形かを出す */
function keihoDryToday() {
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  [['日報', KEIHO_NIPPO_ID, keiho_nippo_, 14], ['健康', KEIHO_HEALTH_ID, keiho_health_, 16]].forEach(c => {
    const sh = SpreadsheetApp.openById(c[1]).getSheetByName('フォームの回答 1'), last = sh.getLastRow(), from = Math.max(2, last - 400);
    const v = sh.getRange(from, 1, last - from + 1, c[3]).getDisplayValues(); let n = 0;
    v.forEach(r => { if (String(r[0]).indexOf(today) !== 0) return; const a = c[2](r); n++; if (a) Logger.log(JSON.stringify({ 元: c[0], 件: a, 届く形: keiho_send_(a.kind, a.areas, a.who, a.detail, true) })); });
    Logger.log(c[0] + ' 今日の行：' + n);
  });
}
/** 試し：勝江さんにだけ、本物と同じ形の知らせを1通送る */
function keihoTest() {
  const t = keiho_pushNames_(/^配送:(テスト|勝江)/); let k = 0;
  t.forEach(nm => { k += pushTo_('配送:' + nm, '【緊急】酒気帯び「有」（試し・三田）', '試しの知らせです。本物のときは、そのエリアのエリア長にも同じものが届きます', ''); });
  Logger.log('勝江さんへ ' + k + '台'); return k;
}


/** 公式アカウントの友だち追加IDを調べるだけ（2026-12-17 勝江さんの指示：福田部長に友だち追加のQRコードを渡すため）。鍵は出さず、IDだけをログに出す */
function lineBasicIdCheck() {
  const p = PropertiesService.getScriptProperties().getProperties();
  Object.keys(p).filter(k => /LINE/i.test(k) && /TOKEN/i.test(k)).forEach(k => {
    try {
      const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/info', { headers: { Authorization: 'Bearer ' + p[k] }, muteHttpExceptions: true });
      const j = JSON.parse(r.getContentText() || '{}');
      Logger.log(k + ' → ' + (j.basicId || ('取れない ' + r.getResponseCode())) + ' ' + (j.displayName || ''));
    } catch (e) { Logger.log(k + ' → 失敗'); }
  });
}

// ===== クレーム製造（2026-12-08作成、2026-12-17 公開のため同じファイルに入れた） =====
/* =====================================================================
 * クレームの製造側の調べ（2026-12-08 追加・チャットより）
 *  製造クレームが工場長に渡ったあと、製造側がやることを順番に進める。
 *   1 受け取った → 2 現物を調べた → 3 製造記録を見た → 4 原因 → 5 その場の対策
 *   → 6 再発防止 → 7 現場のみんなに伝えた → 8 営業へ回答（製造側の完了）
 *  1つ進めるたびに、関係者（担当営業・営業責任者・報告・工場長）に知らせる。
 *  記録は「新規取引申請 一覧」の「クレーム製造の調べ」の表に、1案件1行でたまる。
 *  進められるのは「工場長」「製造」「報告」の役割の人。営業などは見るだけ。
 *  あわせて、その日の弁当の見本写真（インスタから取り込んだもの）を並べて見られる。
 * ===================================================================== */
const MFG_SHEET = 'クレーム製造の調べ';
const MFG_STEPS = [
  { k: 'recv', t: '受け取った', d: '現物（または写真）を工場長が受け取った' },
  { k: 'look', t: '現物を調べた', d: '何が・大きさ・色・材質' },
  { k: 'rec', t: '製造記録を見た', d: '製造日・盛り付けの班・使った食材' },
  { k: 'cause', t: '原因', d: 'どこで入ったか' },
  { k: 'now', t: 'その場の対策', d: 'すぐにやったこと' },
  { k: 'prev', t: '再発防止', d: 'これから変えること' },
  { k: 'tell', t: '現場のみんなに伝えた', d: 'いつ・どうやって・何人に' },
  { k: 'ans', t: '営業へ回答', d: 'お客様への説明に使う文' }];
const MFG_HEAD = ['番号', '企業名', '内容', '段階', '状態', '受け取った日時', '受け取った人', '受け取った物',
  '現物の正体', '大きさ・色・材質', '現物の調べ', '製造日', '盛り付けの班・担当', '使った食材・ロット', '同じ日のほかの苦情', '製造記録のメモ',
  '原因の区分', '原因くわしく', 'その場の対策', '再発防止', '再発防止の開始日', '再発防止の担当',
  '伝えた方法', '伝えた日', '伝えた人数', '営業への回答', '製造の完了日時', '最後に動かした人', '最後に動かした日時', '製造催促', '写真'];
const MFG_OPTS = {
  recvWhat: ['現物を受け取った', '写真だけ', '現物は先方にある', '現物なし'],
  what: ['ビニール片', '髪の毛', '虫', '金属', 'プラスチック', '糸・繊維', '骨・殻', '紙', '木片', 'わからない', 'その他'],
  same: ['なし', 'あり', 'まだ調べ中'],
  cause: ['原材料（仕入れ先）', '仕込み・調理', '盛り付け', '容器・包材', '機械・道具', '配送中', 'お客様側', 'わからない'],
  how: ['朝礼', '班長会議', '掲示', 'ライン', '一人ずつ'] };
const MFG_REMIND_H = 24; // 受け取ってから24時間、回答まで行かずに止まっていたら工場長に1回知らせる

function mfgSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(MFG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(MFG_SHEET);
    sh.getRange(1, 1, 1, MFG_HEAD.length).setValues([MFG_HEAD]).setFontWeight('bold').setBackground('#10223a').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
    sh.setFrozenRows(1); sh.setFrozenColumns(2); sh.setRowHeight(1, 40);
    MFG_HEAD.forEach((h, i) => sh.setColumnWidth(i + 1, /番号|段階|人数/.test(h) ? 60 : /くわしく|調べ|メモ|対策|再発防止$|回答/.test(h) ? 280 : 130));
    sh.getRange('A:A').setHorizontalAlignment('center');
    sh.getRange(2, 1, 999, MFG_HEAD.length).setWrap(true).setVerticalAlignment('top');
  } else if (String(sh.getRange(1, MFG_HEAD.length).getValue()) !== MFG_HEAD[MFG_HEAD.length - 1]) {
    sh.getRange(1, 1, 1, MFG_HEAD.length).setValues([MFG_HEAD]).setFontWeight('bold').setBackground('#10223a').setFontColor('#ffffff');
  }
  return sh;
}

function mfgRows_() {
  const v = mfgSheet_().getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; }).filter(o => o['番号']);
}

function mfgMap_() { const m = {}; mfgRows_().forEach(o => m[o['番号']] = o); return m; }

/** 製造側を進められる人 */
function mfgCan_(me) { return hasRole_(me, '工場長') || hasRole_(me, '製造') || hasRole_(me, '報告'); }

/** 画面に渡す形（clmList から呼ぶ） */
function mfgView_(o) {
  if (!o) return { step: 0, st: '工場長の受け取り待ち' };
  const x = {}; MFG_HEAD.forEach(k => x[k] = o[k]);
  x.step = Number(o['段階']) || 0; x.st = o['状態'];
  return x;
}

/** 製造側を1つ進める（やり直しもできる：同じ段階をもう一度送ると上書き）。d は段階ごとの中身 */
function mfgStep(code, no, key, d) {
  const me = clmMe_(code); d = d || {};
  if (!mfgCan_(me)) throw new Error('製造側の記録は、工場長・製造の人が入れます');
  const si = MFG_STEPS.findIndex(s => s.k === key); if (si < 0) throw new Error('使えない操作です');
  const s = v => String(v == null ? '' : v).trim().slice(0, 1000), need = (v, m) => { if (!s(v)) throw new Error(m); return s(v); };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let o, msg;
  try {
    o = clmRows_().find(r => String(r['番号']) === String(no));
    if (!o || !clmCanSee_(me, o)) throw new Error('案件が見つかりません');
    if (o['種類'] !== '製造クレーム') throw new Error('製造クレームだけが製造側の記録を入れられます');
    const sh = mfgSheet_();
    let m = mfgRows_().find(r => String(r['番号']) === String(no));
    if (!m) { sh.appendRow(MFG_HEAD.map(k => k === '番号' ? o['番号'] : k === '企業名' ? o['企業名'] : k === '内容' ? o['内容'] : k === '段階' ? 0 : '')); m = mfgRows_().find(r => String(r['番号']) === String(no)); }
    const cur = Number(m['段階']) || 0;
    if (si > cur) throw new Error('先に「' + MFG_STEPS[cur].t + '」を入れてください');
    const set = {};
    if (key === 'recv') {
      const w = need(d.what, '受け取った物を選んでください'); if (MFG_OPTS.recvWhat.indexOf(w) < 0) throw new Error('受け取った物を選んでください');
      set['受け取った物'] = w; set['受け取った日時'] = now_(); set['受け取った人'] = me.name; msg = '受け取った：' + w;
    } else if (key === 'look') {
      const w = need(d.what, '現物の正体を選んでください'); set['現物の正体'] = w; set['大きさ・色・材質'] = s(d.size); set['現物の調べ'] = s(d.memo);
      msg = '現物を調べた：' + w + (s(d.size) ? '（' + s(d.size) + '）' : '') + (s(d.memo) ? '　' + s(d.memo) : '');
    } else if (key === 'rec') {
      set['製造日'] = need(d.day, '製造日を入れてください'); set['盛り付けの班・担当'] = s(d.line); set['使った食材・ロット'] = s(d.lot);
      set['同じ日のほかの苦情'] = MFG_OPTS.same.indexOf(s(d.same)) >= 0 ? s(d.same) : ''; set['製造記録のメモ'] = s(d.memo);
      msg = '製造記録を見た：製造日 ' + set['製造日'] + (set['盛り付けの班・担当'] ? '・' + set['盛り付けの班・担当'] : '') + (set['同じ日のほかの苦情'] ? '・同じ日のほかの苦情 ' + set['同じ日のほかの苦情'] : '');
    } else if (key === 'cause') {
      const c = need(d.kind, '原因の区分を選んでください'); if (MFG_OPTS.cause.indexOf(c) < 0) throw new Error('原因の区分を選んでください');
      set['原因の区分'] = c; set['原因くわしく'] = need(d.memo, '原因をくわしく書いてください'); msg = '原因：' + c + '　' + set['原因くわしく'];
    } else if (key === 'now') {
      set['その場の対策'] = need(d.memo, 'その場でやったことを書いてください'); msg = 'その場の対策：' + set['その場の対策'];
    } else if (key === 'prev') {
      set['再発防止'] = need(d.memo, 'これから変えることを書いてください'); set['再発防止の開始日'] = s(d.from); set['再発防止の担当'] = s(d.who);
      msg = '再発防止：' + set['再発防止'] + (set['再発防止の開始日'] ? '（' + set['再発防止の開始日'] + 'から' + (set['再発防止の担当'] ? '・' + set['再発防止の担当'] : '') + '）' : '');
    } else if (key === 'tell') {
      const h = need(d.how, '伝えた方法を選んでください'); set['伝えた方法'] = h; set['伝えた日'] = need(d.day, '伝えた日を入れてください'); set['伝えた人数'] = s(d.n);
      msg = '現場に伝えた：' + set['伝えた日'] + '・' + h + (set['伝えた人数'] ? '・' + set['伝えた人数'] + '人' : '');
    } else if (key === 'ans') {
      set['営業への回答'] = need(d.memo, 'お客様への説明に使う文を書いてください'); set['製造の完了日時'] = now_(); msg = '営業へ回答（製造側の完了）：' + set['営業への回答'];
    }
    const next = Math.max(cur, si + 1);
    set['段階'] = next; set['状態'] = next >= MFG_STEPS.length ? '回答済み' : '「' + MFG_STEPS[next].t + '」待ち';
    set['最後に動かした人'] = me.name; set['最後に動かした日時'] = now_(); set['製造催促'] = '';
    Object.keys(set).forEach(k => sh.getRange(m._row, MFG_HEAD.indexOf(k) + 1).setValue(set[k]));
    // 現物の所在を合わせる（受け取ったら「原因を調べ中」、回答したら「保管・終わり」）
    if (key === 'recv' && d.what === '現物を受け取った') { const c = clmSheet_(CLM_SHEET, CLM_HEAD); c.getRange(o._row, CLM_HEAD.indexOf('現物の所在') + 1).setValue('原因を調べ中'); c.getRange(o._row, CLM_HEAD.indexOf('現物の係') + 1).setValue(me.name); o['現物の所在'] = '原因を調べ中'; clmLog_(o['番号'], me.name, '現物：原因を調べ中（' + me.name + '）'); }
    if (key === 'ans' && clmGenOpen_(o)) { const c = clmSheet_(CLM_SHEET, CLM_HEAD); c.getRange(o._row, CLM_HEAD.indexOf('現物の所在') + 1).setValue('保管・終わり'); clmLog_(o['番号'], me.name, '現物：保管・終わり'); }
    clmLog_(o['番号'], me.name, '製造 ' + (si + 1) + '/' + MFG_STEPS.length + ' ' + msg);
  } finally { lock.releaseLock(); }
  const head = key === 'ans' ? '【製造から回答・クレーム 番号' + o['番号'] + '】' : '【製造の調べ ' + (si + 1) + '/' + MFG_STEPS.length + '・クレーム 番号' + o['番号'] + '】';
  clmNotify_(o, me.name, head + o['企業名'] + '\n' + me.name + '：' + msg + (key === 'ans' ? '\n担当の営業さんは、この回答でお客様に説明して「対応した」を押してください' : ''));
  return true;
}

/** 製造側の写真を足す（調べた現物など）。写真はクレームの写真と同じフォルダーに入れ、この表の「写真」に残す */
function mfgPhoto(code, no, photos) {
  const me = clmMe_(code);
  if (!mfgCan_(me)) throw new Error('製造側の写真は、工場長・製造の人が入れます');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let o, ids;
  try {
    o = clmRows_().find(r => String(r['番号']) === String(no));
    if (!o || !clmCanSee_(me, o)) throw new Error('案件が見つかりません');
    const m = mfgRows_().find(r => String(r['番号']) === String(no));
    if (!m) throw new Error('先に「受け取った」を入れてください');
    ids = clmPhotos_(o['番号'], '製造_' + o['企業名'], photos);
    if (!ids.length) throw new Error('写真を選んでください');
    const cur = String(m['写真'] || '').split(',').filter(Boolean).concat(ids);
    mfgSheet_().getRange(m._row, MFG_HEAD.indexOf('写真') + 1).setValue(cur.join(','));
    clmLog_(o['番号'], me.name, '製造：写真を足した（' + ids.length + '枚）');
  } finally { lock.releaseLock(); }
  clmNotify_(o, me.name, '【製造の調べ・クレーム 番号' + o['番号'] + '】' + o['企業名'] + '\n' + me.name + '：調べた写真を' + ids.length + '枚足しました');
  return true;
}

/** clmRemind から呼ぶ：受け取ってから24時間たっても回答まで行っていない案件を、工場長に1回知らせる */
function mfgRemind_() {
  const sh = mfgSheet_(), now = new Date();
  mfgRows_().filter(m => (Number(m['段階']) || 0) < MFG_STEPS.length && !m['製造催促'] && m['受け取った日時']).forEach(m => {
    const t = new Date(String(m['最後に動かした日時'] || m['受け取った日時']).replace(/-/g, '/'));
    if (isNaN(t) || (now - t) / 3600000 < MFG_REMIND_H) return;
    sh.getRange(m._row, MFG_HEAD.indexOf('製造催促') + 1).setValue(now_());
    clmLog_(m['番号'], '自動', '製造の調べが' + MFG_REMIND_H + '時間止まっているため工場長に知らせた');
    roleHolders_('工場長').forEach(s => clmPush_(s, '【製造の調べが止まっています】' + m['企業名'] + '（' + m['内容'] + '）\n今：' + m['状態'] + '\n' + MFG_REMIND_H + '時間動いていません。続きを入れてください'));
  });
  // 製造クレームが入ってから2時間、工場長がまだ「受け取った」を押していないとき
  const done = mfgMap_();
  clmRows_().filter(o => o['種類'] === '製造クレーム' && o['状態'] !== '完了' && !(done[o['番号']] && done[o['番号']]['受け取った日時'])).forEach(o => {
    const t = new Date(String(o['発生日時']).replace(/-/g, '/'));
    if (isNaN(t) || (now - t) / 3600000 < 2) return;
    const key = 'mfg_recv_' + o['番号'], p = PropertiesService.getScriptProperties();
    if (p.getProperty(key)) return; p.setProperty(key, now_());
    clmLog_(o['番号'], '自動', '工場長がまだ受け取っていないため知らせた');
    roleHolders_('工場長').forEach(s => clmPush_(s, '【製造クレーム・まだ受け取っていません】' + o['企業名'] + '（' + o['内容'] + '）\n入ってから2時間たちました。現物か写真を受け取ったら「受け取った」を押してください'));
  });
}

/* =====================================================================
 * その日の弁当の見本写真（会社のインスタから毎日取り込む）
 *  ドライブ「新規取引申請アプリ／弁当の見本写真」に 年-月-日_番号.jpg で保存し、
 *  クレームの画面・営業手帳のホームから、その日（製造日）の写真を見られるようにする。
 *  取り込み方（スクリプトプロパティ）：
 *   IG_TOKEN と IG_USER_ID があれば、インスタの公式のつなぎ方（グラフ）で取る（確実）
 *   無ければ IG_NAME（アカウント名）で、公開されているページから取る（インスタ側で止められることがある）
 *  毎朝8時半に1回動かす（インスタにはだいたい8時に上がる）。同じ投稿は2回取らない。
 * ===================================================================== */
const BENTO_FOLDER_NAME = '弁当の見本写真';

function bentoFolder_() {
  const p = PropertiesService.getScriptProperties();
  let id = p.getProperty('BENTO_FOLDER'), f = null;
  try { if (id) f = DriveApp.getFolderById(id); } catch (e) {}
  if (!f) {
    const parent = DriveApp.getFolderById(CLM_PHOTO_PARENT), it = parent.getFoldersByName(BENTO_FOLDER_NAME);
    f = it.hasNext() ? it.next() : parent.createFolder(BENTO_FOLDER_NAME);
    p.setProperty('BENTO_FOLDER', f.getId());
  }
  return f;
}

/** インスタの新しい投稿（写真）を取ってくる。[{id, url, time(Date), cap}] */
function bentoInstaPosts_() {
  const tok = prop_('IG_TOKEN'), uid = prop_('IG_USER_ID');
  if (tok && uid) {
    const r = UrlFetchApp.fetch('https://graph.instagram.com/v21.0/' + uid + '/media?fields=id,media_type,media_url,thumbnail_url,timestamp,caption,children{media_type,media_url}&limit=12&access_token=' + encodeURIComponent(tok), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('インスタから取れませんでした（' + r.getResponseCode() + '）');
    const out = [];
    (JSON.parse(r.getContentText()).data || []).forEach(m => {
      const imgs = m.media_type === 'CAROUSEL_ALBUM' ? ((m.children && m.children.data) || []).filter(c => c.media_type === 'IMAGE').map(c => c.media_url) : [m.media_type === 'VIDEO' ? m.thumbnail_url : m.media_url];
      imgs.filter(Boolean).forEach((u, i) => out.push({ id: m.id + '_' + i, url: u, time: new Date(m.timestamp), cap: m.caption || '' }));
    });
    return out;
  }
  const name = prop_('IG_NAME') || 'lunch_karin'; // 会社のインスタ（ランチ花梨）
  const r = UrlFetchApp.fetch('https://i.instagram.com/api/v1/users/web_profile_info/?username=' + encodeURIComponent(name), { muteHttpExceptions: true, headers: { 'x-ig-app-id': '936619743392459', 'User-Agent': 'Mozilla/5.0 (Linux; Android 14) AppleWebKit/537.36 Chrome/124 Mobile Safari/537.36' } });
  if (r.getResponseCode() !== 200) throw new Error('インスタの公開ページから取れませんでした（' + r.getResponseCode() + '）。公式のつなぎ方（IG_TOKEN）に切り替えてください');
  const edges = (((JSON.parse(r.getContentText()).data || {}).user || {}).edge_owner_to_timeline_media || {}).edges || [], out = [];
  edges.forEach(e => {
    const n = e.node, cap = (((n.edge_media_to_caption || {}).edges || [])[0] || {}).node;
    const kids = ((n.edge_sidecar_to_children || {}).edges || []).map(x => x.node).filter(x => !x.is_video);
    (kids.length ? kids : [n]).forEach((k, i) => out.push({ id: n.id + '_' + i, url: k.display_url, time: new Date(n.taken_at_timestamp * 1000), cap: cap ? cap.text : '' }));
  });
  return out;
}

/** 写真の日付：説明文に「12月8日」などがあればその日（年は投稿日に近い方）、無ければ投稿した日 */
function bentoDayOf_(time, cap) {
  const m = String(cap || '').normalize('NFKC').match(/(\d{1,2})月(\d{1,2})日/);
  if (!m) return Utilities.formatDate(time, 'Asia/Tokyo', 'yyyy-MM-dd');
  const y = Number(Utilities.formatDate(time, 'Asia/Tokyo', 'yyyy')), mo = Number(m[1]), d = Number(m[2]);
  const pick = [y - 1, y, y + 1].map(yy => new Date(yy, mo - 1, d)).sort((a, b) => Math.abs(a - time) - Math.abs(b - time))[0];
  return Utilities.formatDate(pick, 'Asia/Tokyo', 'yyyy-MM-dd');
}

/** 自動の仕事：インスタの新しい写真をドライブに取り込む */
function bentoFetch() {
  const p = PropertiesService.getScriptProperties(), seen = JSON.parse(p.getProperty('BENTO_SEEN') || '[]');
  let posts;
  try { posts = bentoInstaPosts_(); }
  catch (e) {
    const k = 'BENTO_ERR_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
    if (prop_('BENTO_ERR_NOTIFY') === '1' && !p.getProperty(k)) { p.setProperty(k, '1'); roleHolders_('報告').forEach(s => { try { pushTo_(s.name, '弁当の写真を取り込めませんでした', String(e.message || e), ''); } catch (x) {} }); }
    console.log('bentoFetch ' + e); return 0;
  }
  const folder = bentoFolder_(); let n = 0;
  posts.filter(x => seen.indexOf(x.id) < 0).sort((a, b) => a.time - b.time).forEach(x => {
    try {
      const b = UrlFetchApp.fetch(x.url).getBlob(), day = bentoDayOf_(x.time, x.cap);
      const f = folder.createFile(b.setName(day + '_' + x.id + '.jpg'));
      f.setDescription(String(x.cap).slice(0, 900));
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      seen.push(x.id); n++;
    } catch (e) { console.log('bento save ' + e); }
  });
  p.setProperty('BENTO_SEEN', JSON.stringify(seen.slice(-300)));
  if (n) CacheService.getScriptCache().remove('bento_list_v1');
  return n;
}

/** 取り込んだ写真の一覧（新しい順）[{day, id, cap}] */
function bentoList_() {
  const c = CacheService.getScriptCache(), hit = c.get('bento_list_v1');
  if (hit) return JSON.parse(hit);
  const out = [], it = bentoFolder_().getFiles();
  while (it.hasNext()) { const f = it.next(), m = f.getName().match(/^(\d{4}-\d{2}-\d{2})_/); if (m) out.push({ day: m[1], id: f.getId(), cap: String(f.getDescription() || '').slice(0, 200) }); }
  out.sort((a, b) => a.day < b.day ? 1 : a.day > b.day ? -1 : 0);
  try { c.put('bento_list_v1', JSON.stringify(out.slice(0, 200)), 1800); } catch (e) {}
  return out;
}

/** その日の弁当の見本写真（合言葉がある人ならだれでも）。day を省くと今日。その日が無ければ近い前の日を返す */
function bentoDay(code, day) {
  if (!staff_(code)) throw new Error('合言葉が違います');
  const want = String(day || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd')).replace(/\//g, '-').slice(0, 10);
  const all = bentoList_(), hit = all.filter(x => x.day === want);
  if (hit.length) return bentoWithMap_({ day: want, exact: true, photos: hit });
  const before = all.find(x => x.day < want);
  return bentoWithMap_(before ? { day: before.day, exact: false, photos: all.filter(x => x.day === before.day) } : { day: want, exact: false, photos: [] });
}

/** 最初に1回だけ：表と、写真の取り込み（毎朝8時半）の自動の仕事を入れる。前の取り込みの予定があれば消して入れ直す */
function mfgSetup() {
  mfgSheet_(); bentoFolder_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'bentoFetch').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('bentoFetch').timeBased().everyDays(1).atHour(8).nearMinute(30).inTimezone('Asia/Tokyo').create();
  Logger.log('取り込んだ枚数：' + bentoFetch());
}
/** 2026-12-17 勝江さんの指示（お弁当の写真）：インスタはグーグルの側から取ると止められる（429）ので、
 *  会社パソコンのブラウザで読んだ写真をここへ送って入れる。key はスクリプトプロパティ BENTO_KEY と同じもの */
function bentoPut(key, day, b64, cap, id, rep) {
  const k = prop_('BENTO_KEY');
  if (!k || String(key) !== k) throw new Error('鍵が違います');
  day = String(day || '').slice(0, 10); id = String(id || '').replace(/[^\w-]/g, '').slice(0, 60);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day) || !id || !b64) throw new Error('日付・番号・写真が要ります');
  const p = PropertiesService.getScriptProperties(), seen = JSON.parse(p.getProperty('BENTO_SEEN') || '[]');
  if (seen.indexOf(id) >= 0 && !rep) return { ok: true, dup: true };
  if (rep) { const it = bentoFolder_().getFilesByName(day + '_' + id + '.jpg'); while (it.hasNext()) it.next().setTrashed(true); } // 2026-12-17 切れていない写真に入れ替える
  const blob = Utilities.newBlob(Utilities.base64Decode(String(b64)), 'image/jpeg', day + '_' + id + '.jpg');
  const f = bentoFolder_().createFile(blob);
  f.setDescription(String(cap || '').slice(0, 900));
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  if (seen.indexOf(id) < 0) seen.push(id); p.setProperty('BENTO_SEEN', JSON.stringify(seen.slice(-300)));
  CacheService.getScriptCache().remove('bento_list_v1');
  if (prop_('ANTHROPIC_KEY')) { try { bentoMapMake_(f.getId()); } catch (e) { console.log('bentoMap ' + e); } } // 2026-12-17 入れたらすぐAIでマスを決める
  return { ok: true, id: f.getId() };
}

/** 最初に1回：写真を送るときの鍵を作る（作ったら会社パソコンの決めたファイルに置く） */
function bentoKeySetup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('BENTO_KEY')) p.setProperty('BENTO_KEY', Utilities.getUuid().replace(/-/g, ''));
  Logger.log('BENTO_KEY を作りました（中身はスクリプトプロパティで確認）');
}


/** 2026-12-17 勝江さんの指示（お弁当の写真）：配送手帳など別のアプリからも今日の華弁当を出せるように。インスタで公開している写真とおかずだけなので合言葉なし */
function bentoToday(day) {
  const want = String(day || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd')).replace(/\//g, '-').slice(0, 10);
  const all = bentoList_(), hit = all.filter(x => x.day === want);
  if (hit.length) return { day: want, exact: true, photos: hit.slice(0, 1) };
  const before = all.find(x => x.day < want);
  return before ? { day: before.day, exact: false, photos: all.filter(x => x.day === before.day).slice(0, 1) } : { day: want, exact: false, photos: [] };
}


/** 2026-12-17 勝江さんの指示（1-4）：事務所手帳のクレーム入力で、今日の華弁当の写真のマスを押すとおかずの名前が入るように。
 *  毎朝、写真が入ったらAI（エーピーアイ）が写真を見て「どのマスに何のおかずか」を決める（勝江さんが「AIで毎朝自動」を選んだ）。
 *  鍵はスクリプトプロパティ ANTHROPIC_KEY だけに置く（記録には書かない）。外れたときは事務所の人が画面で直せる（bentoMapFix）。 */
function bentoMapOf_(id) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('BMAP_' + id) || 'null'); } catch (e) { return null; }
}
function bentoWithMap_(r) {
  (r.photos || []).forEach(p => { const m = bentoMapOf_(p.id); p.map = m ? m.b : null; p.mapBy = m ? m.by : ''; });
  return r;
}
function bentoBoxes_(a) {
  return (a || []).filter(x => x && x.n).map(x => ({ n: String(x.n).slice(0, 30), x: +x.x, y: +x.y, w: +x.w, h: +x.h }))
    .filter(x => [x.x, x.y, x.w, x.h].every(v => isFinite(v) && v >= 0 && v <= 1) && x.w > 0.02 && x.h > 0.02).slice(0, 16);
}
function bentoMapMake_(id) {
  const key = prop_('ANTHROPIC_KEY'); if (!key) throw new Error('エーピーアイの鍵がまだありません');
  const f = DriveApp.getFileById(id), cap = String(f.getDescription() || '');
  const prompt = 'これは弁当屋の「華弁当」の写真です。インスタの説明文は次のとおり：\n' + cap +
    '\n\n説明文の「・」で始まる行がおかずの名前です。写真の弁当箱の中で、それぞれのおかずが入っているマス（仕切り）の位置を答えてください。' +
    'ライスが写っていれば「ライス」も入れてください。弁当箱の外（写真の下の印刷のメニュー表・文字など）は入れないでください。' +
    '位置は写真全体を幅1・高さ1とした割合で、x・y はマスの左上、w・h は幅と高さ。名前は説明文の書き方のまま（「煮物（さつま芋・厚揚げ）」なら「煮物」でよい）。' +
    'JSONの配列だけを答えてください。例：[{"n":"カニクリームコロッケ","x":0.08,"y":0.12,"w":0.4,"h":0.3}]';
  const r = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: prop_('BENTO_AI_MODEL') || 'claude-sonnet-5-5', max_tokens: 1500,
      messages: [{ role: 'user', content: [
        { type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: Utilities.base64Encode(f.getBlob().getBytes()) } },
        { type: 'text', text: prompt }] }] })
  });
  if (r.getResponseCode() !== 200) throw new Error('AIが答えませんでした（' + r.getResponseCode() + '）' + r.getContentText().slice(0, 200));
  const t = (JSON.parse(r.getContentText()).content || []).map(c => c.text || '').join('');
  const m = t.match(/\[[\s\S]*\]/); if (!m) throw new Error('AIの答えが読めませんでした');
  const b = bentoBoxes_(JSON.parse(m[0]));
  if (!b.length) throw new Error('AIがマスを見つけられませんでした');
  PropertiesService.getScriptProperties().setProperty('BMAP_' + id, JSON.stringify({ by: 'AI', at: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'), b: b }));
  return b;
}
/** 今日の写真で、まだマスが決まっていないものをAIで決める（写真を入れたとき bentoPut から自動で呼ぶ。手で動かしてもよい） */
function bentoMapToday() {
  if (!prop_('ANTHROPIC_KEY')) { console.log('bentoMapToday：鍵なし'); return 0; }
  const day = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  let n = 0;
  bentoList_().filter(x => x.day === day).forEach(x => {
    if (bentoMapOf_(x.id)) return;
    try { const b = bentoMapMake_(x.id); n++; console.log('bentoMapToday ' + x.id + ' ' + b.map(y => y.n).join('・')); }
    catch (e) { console.log('bentoMapToday ' + e); }
  });
  return n;
}
/** 事務所の人が画面でマスの名前を直したとき（合言葉がある人だけ） */
function bentoMapFix(code, id, boxes) {
  if (!staff_(code)) throw new Error('合言葉が違います');
  id = String(id || '').replace(/[^\w-]/g, '');
  if (!bentoList_().some(x => x.id === id)) throw new Error('写真が見つかりません');
  const b = bentoBoxes_(boxes); if (!b.length) throw new Error('マスがありません');
  PropertiesService.getScriptProperties().setProperty('BMAP_' + id, JSON.stringify({ by: '人', at: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'), b: b }));
  return { ok: true };
}

/** 2026-12-17 勝江さんの決定（鍵を使わず、朝8時10分の自動の仕事のクロードが写真を見てマスを決めて送る）。
 *  bentoPut と同じ鍵（BENTO_KEY）。その日のいちばん新しい写真にマスを付ける。boxes は [{n:おかず名, x, y, w, h}]（写真全体を1とした割合、x・y は左上） */
function bentoMapPut(key, day, boxes) {
  const k = prop_('BENTO_KEY');
  if (!k || String(key) !== k) throw new Error('鍵が違います');
  day = String(day || '').slice(0, 10);
  const p = bentoList_().filter(x => x.day === day)[0];
  if (!p) throw new Error('その日の写真がありません');
  const b = bentoBoxes_(boxes); if (!b.length) throw new Error('マスがありません');
  PropertiesService.getScriptProperties().setProperty('BMAP_' + p.id, JSON.stringify({ by: 'クロード（朝の取り込み）', at: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'), b: b }));
  return { ok: true, id: p.id, n: b.length };
}
API_FNS.push('bentoMapPut');


/* ===== 配送員さんへ即座に届ける知らせ（2026-12-18 勝江さん「ミスや営業からの申告は即座に通知されて中身も見える？」→ 4つ全部を選んだ） =====
   1分ごとの shiraseWatch が、次の4つを見張り、その日そのコースを走る人（シフト表）にだけ届ける。元の表には書かない（見るだけ）。
   ①配送ミス・クレーム（クレーム記録の新しい行）②注文の変更（配送 注文ビュー。デリの取り込みのあと）③エリア長からの連絡（表「配送の知らせ_依頼」。配送手帳から入る）④申告の数の変更
   送る相手のしぼり：SHIRASE_NAMES に名前がある人だけに送る（「全員」で全員）。空なら、だれにも送らず「配送の知らせ_記録」に残すだけ */
const SH_HOME = 'https://script.google.com/macros/s/AKfycbzrIcO22Uxb_USgoQugMuhRH3dpFt8Bith2ngbxRE-oGCvdSu3_dDiGCjroZYB-OLGF5w/exec';
const SH_CHUMON = 'https://script.google.com/macros/s/AKfycbz4bJPwPG0x3Thure02KY2F7mv_wIRsx5fx59RqccFTlve9gZiNQ2DoA7iOyYMx6Pb9/exec?api=data';
const SH_LOG = '配送の知らせ_記録', SH_LOG_HEAD = ['日時', '種類', 'コース', '走る日', '宛先', '題', '中身', '結果'];
const SH_REQ = '配送の知らせ_依頼', SH_REQ_HEAD = ['日時', 'だれから', '宛先', '中身', '送った'];
const SH_ALIAS = { '新ダイセル': ['ダイセル'], 'DB': ['デービー'], '日鉄外': ['新日鉄外'], 'IHI': ['IHIトラック'], 'ナブ乳販': ['ナブテスコ便', '乳販'], 'たつの': ['竜野'] }; // デリの名前→シフト表の名前
function shYmd_(d) { return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd'); }
function shMd_(ymd) { const d = new Date(ymd.replace(/-/g, '/') + ' 12:00'); return (d.getMonth() + 1) + '/' + d.getDate() + '（' + '日月火水木金土'[d.getDay()] + '）'; }
/** コースの名前をそろえる：「東条(土夕)コース」→「東条」 */
function shCourse_(s) { return String(s || '').normalize('NFKC').replace(/[\s　]/g, '').replace(/\((夕|土|日|土夕|日夕)\)/g, '').replace(/コース$/, ''); }
/** 配送手帳から：日ごとの「コース→走る人」と、今日と次の平日の申告の数 */
function shDare_(num) {
  const c = CacheService.getScriptCache(); if (!num) { const h = c.get('sh_dare'); if (h) return JSON.parse(h); }
  const r = UrlFetchApp.fetch(SH_HOME + '?p=dare&n=' + (num ? 1 : 0) + '&t=' + encodeURIComponent(haisouSig_('だれ|' + shYmd_(new Date()))), { muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText()); if (j.ng) throw new Error('配送手帳：' + j.ng);
  try { c.put('sh_dare', JSON.stringify({ run: j.run }), 300); } catch (e) {}
  return j;
}
/** その日そのコースを走る人 */
function shWho_(run, ymd, course) {
  const day = (run || {})[ymd] || {}, k = shCourse_(course), al = SH_ALIAS[k]; const out = [];
  Object.keys(day).forEach(x => { const n = shCourse_(x), ns = n.split(/[,、・\/+]/); if (n === k || ns.indexOf(k) >= 0 || (al && al.some(a => a === n || ns.indexOf(a) >= 0)) || (k === '日鉄' && /^新日鉄\([ABC・]+\)$/.test(n))) day[x].forEach(p => { if (out.indexOf(p) < 0) out.push(p); }); });
  return out;
}
/** 1人に送る。しぼりに入っていない人には送らず、記録だけ残す */
function shSend_(kind, course, ymd, name, title, body) {
  const allow = String(prop_('SHIRASE_NAMES') || '').split(/[,、]/).map(s => s.trim()).filter(Boolean), nm = s => String(s).replace(/[\s　]/g, '');
  let res = '送っていない（記録だけ）';
  if (allow.indexOf('全員') >= 0 || allow.some(a => nm(a) === nm(name))) {
    clmSheet_('配送の知らせ', ['日時', '名前', '題', '中身', 'リンク']).appendRow([new Date(), String(name), String(title), String(body).slice(0, 300), '']);
    SpreadsheetApp.flush();
    const n = pushTo_('配送:' + name, title, body, ''); res = n ? n + '台に届けた' : '知らせを入れたスマホがない（手帳とウィジェットには出る）';
  }
  clmSheet_(SH_LOG, SH_LOG_HEAD).appendRow([now_(), kind, course, "'" + ymd, name, title, String(body).slice(0, 300), res]);
  return res;
}
function shToCourse_(kind, run, ymd, course, title, body) {
  const who = shWho_(run, ymd, course);
  if (!who.length) { clmSheet_(SH_LOG, SH_LOG_HEAD).appendRow([now_(), kind, course, "'" + ymd, '', title, String(body).slice(0, 300), '走る人がシフト表から分からない']); return 0; }
  who.forEach(n => shSend_(kind, course, ymd, n, title, body)); return who.length;
}

function shiraseWatch() {
  const t = new Date(), h = Number(Utilities.formatDate(t, 'Asia/Tokyo', 'H')), mi = Number(Utilities.formatDate(t, 'Asia/Tokyo', 'm'));
  if (h < 4 || h >= 21) return;
  const c = CacheService.getScriptCache(); if (c.get('sh_run')) return; c.put('sh_run', '1', 240); // 前の回がまだ動いていたら重ねない（ほかの仕組みのロックは使わない）
  try {
    [['クレーム', shClaim_, 1], ['連絡', shRequest_, 1], ['申告', shShinkoku_, 3], ['注文', shChumon_, 5]].forEach(x => { if (mi % x[2]) return; try { x[1](); } catch (e) { console.error('配送の知らせ ' + x[0] + '：' + e); } });
  } finally { c.remove('sh_run'); }
}
/** ①配送ミス・クレーム */
function shClaim_() {
  const p = PropertiesService.getScriptProperties(), sh = ss_().getSheetByName(CLM_SHEET); if (!sh) return;
  const last = sh.getLastRow(), prev = Number(p.getProperty('SH_CLM_ROW') || 0);
  if (!prev || last < prev) { p.setProperty('SH_CLM_ROW', String(last)); return; } if (last === prev) return;
  const v = sh.getRange(prev + 1, 1, last - prev, CLM_HEAD.length).getDisplayValues(), run = shDare_().run, ymd = shYmd_(new Date());
  v.forEach(r => { const o = {}; CLM_HEAD.forEach((k, i) => o[k] = r[i]); if (!o['番号'] || /テスト/.test(o['企業名'])) return;
    shToCourse_('クレーム', run, ymd, o['コース'], '【' + o['種類'] + '】' + o['企業名'], o['内容'] + '：' + o['内容詳細']); });
  p.setProperty('SH_CLM_ROW', String(last));
}
/** ③エリア長からの連絡 */
function shRequest_() {
  const sh = ss_().getSheetByName(SH_REQ); if (!sh || sh.getLastRow() < 2) return;
  const n = Math.min(60, sh.getLastRow() - 1), r0 = sh.getLastRow() - n + 1, v = sh.getRange(r0, 1, n, 5).getValues();
  v.forEach((r, i) => { if (r[4] || !r[2]) return; sh.getRange(r0 + i, 5).setValue(now_()); shSend_('連絡', '', shYmd_(new Date()), String(r[2]), '【エリア長 ' + String(r[1]).split(/[\s　]/)[0] + 'さん】', String(r[3])); });
}
/** ④申告の数：前に見た数と変わり、次に見たときも同じ（打っている途中でない）なら知らせる。空から初めて入ったときは知らせない */
function shShinkoku_() {
  const j = shDare_(true), num = j.num || {}, c = CacheService.getScriptCache(), p = PropertiesService.getScriptProperties();
  Object.keys(num).forEach(ymd => {
    const key = 'SH_SK_' + ymd; let base = null; try { base = JSON.parse(p.getProperty(key) || 'null'); } catch (e) {}
    const now = num[ymd], ck = 'sh_sk_' + ymd, before = JSON.parse(c.get(ck) || '{}'); c.put(ck, JSON.stringify(now), 1800);
    if (!base) { p.setProperty(key, JSON.stringify(now)); return; }
    let ch = false;
    Object.keys(now).forEach(co => { const a = base[co], b = now[co]; if (JSON.stringify(a) === JSON.stringify(b)) return;
      if (!a) { base[co] = b; ch = true; return; } if (JSON.stringify(before[co]) !== JSON.stringify(b)) return;
      const d = []; Object.keys(Object.assign({}, a, b)).forEach(it => { if ((a[it] || 0) !== (b[it] || 0)) d.push(it + ' ' + (a[it] || 0) + '→' + (b[it] || 0)); });
      base[co] = b; ch = true; if (d.length) shToCourse_('申告', j.run, ymd, co, '【申告が変わりました】' + shMd_(ymd) + ' ' + co, d.join('　')); });
    if (ch) p.setProperty(key, JSON.stringify(base));
  });
  Object.keys(p.getProperties()).forEach(k => { if (/^SH_SK_/.test(k) && k.slice(6) < shYmd_(new Date())) p.deleteProperty(k); });
}
/** ②注文の変更：注文ビューが新しくなったら、今日から次の平日までの変更を、コースごとに1通にまとめる */
function shChumon_(dry) {
  const p = PropertiesService.getScriptProperties(), j = JSON.parse(UrlFetchApp.fetch(SH_CHUMON, { muteHttpExceptions: true }).getContentText());
  if (!j.ok) return; const d = j.data, prev = p.getProperty('SH_CHU_ASOF'); if (!dry && prev === d.asof) return;
  if (!dry) p.setProperty('SH_CHU_ASOF', d.asof); if (!dry && !prev) return;
  const t = new Date(), from = shYmd_(t), e = new Date(t); do { e.setDate(e.getDate() + 1); } while (e.getDay() === 0 || e.getDay() === 6); const to = shYmd_(e), g = {};
  d.changes.forEach(x => { const ymd = d.dates[x[0]].replace(/\//g, '-'); if (ymd < from || ymd > to) return; const co = shCourse_(d.courses[x[5]][1]), k = ymd + '|' + co; (g[k] = g[k] || []).push(d.custs[x[1]][1] + ' ' + d.prods[x[2]] + ' ' + x[3] + '→' + x[4]); });
  const run = shDare_().run; if (dry) return Object.keys(g).map(k => k + '（' + g[k].length + '件）→' + (shWho_(run, k.split('|')[0], k.split('|')[1]).join('・') || '分からない') + '：' + g[k].slice(0, 2).join(' / '));
  Object.keys(g).forEach(k => { const a = k.split('|'); shToCourse_('注文', run, a[0], a[1], '【注文の変更】' + shMd_(a[0]) + ' ' + a[1] + ' ' + g[k].length + '件', g[k].slice(0, 8).join('\n') + (g[k].length > 8 ? '\nほか' + (g[k].length - 8) + '件（手帳の「注文」で見られます）' : '')); });
}
/** 確かめ（送らない・書かない） */
function shDryRun() {
  const t0 = Date.now(), j = shDare_(true), ymd = shYmd_(new Date());
  Logger.log('配送手帳から ' + (Date.now() - t0) + 'ミリ秒　日＝' + Object.keys(j.run).map(d => d + ' ' + Object.keys(j.run[d]).length + 'コース').join('／'));
  Logger.log('申告の日＝' + Object.keys(j.num).map(d => d + ' ' + Object.keys(j.num[d]).length + 'コース 例 花田=' + JSON.stringify(j.num[d]['花田'])).join('／'));
  const no = []; Object.keys(j.num).forEach(d => Object.keys(j.num[d]).forEach(co => { if (!shWho_(j.run, d, co).length) no.push(d.slice(5) + ' ' + co); })); Logger.log('申告で走る人が分からないコース：' + no.join('、'));
  Logger.log('クレームの例：今日の花田→' + shWho_(j.run, ymd, '花田コース').join('・') + '　加東→' + shWho_(j.run, ymd, '加東コース').join('・'));
  const a = shChumon_(true); Logger.log('注文 ' + a.length + '通\n' + a.join('\n'));
  Logger.log('送る人のしぼり：' + (prop_('SHIRASE_NAMES') || '空（だれにも送らない）'));
}
/** 見張りを入れる（何度動かしても1つだけ） */
function shiraseInstall() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'shiraseWatch').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('shiraseWatch').timeBased().everyMinutes(1).create(); Logger.log('見張りを入れた。しぼり：' + (prop_('SHIRASE_NAMES') || '空（だれにも送らない）'));
}


/* 2026-12-21 勝江さん「川元さんの配送手帳におくって」：年末の調査票のまだの得意先53軒を、川元 奈々さんだけに送る（1回だけ使う）。
   dry=true なら送らず、届く台数だけ返す。表「配送の知らせ」には全文を残す（手帳・ウィジェットで読めるように） */
function sendKawamotoChosa20261221(dry) {
  const name = '川元 奈々', title = '年末年始の調査票：まだの得意先53軒';
  const body = "年末年始の調査票で、まだ回収できていない得意先が53軒あります（12/19の時点。デリに入っている所は外しています）。今日の配達のときに担当の方から聞いてもらい、スマホの一覧に入れてもらえますか。入った分はそのまま年末の数に入ります。\n\n【浜 9】JFE条鋼、ニヤクコーポレーション、ダイナックス工業 第4工場、しろみず協力会社、エスケーテック 白浜工場、三菱定検工事務所、シバタ姫路営業所、新日本熱学、繫栄社 白浜\n【日鉄外 6】日鉄ケミカル&マテリアル マイクロン事業部、熊渕自動車板金、高浜倶楽部、ニッコクトラスト東、ケミカルグラウト、明昇工業\n【三木 6】エフピコイーストロジ、エフピコウエストロジ、エフピコ物流 関西ハブセンター、吉岡製作所、稲継木工、福村鉄工所\n【飾磨 4】日鉄高炉セメント、日新運輸配送センター、日伸運輸配送センター日伸鋼業、横川自動車\n【町内 2】姫路パルプ、デービー精工 姫路工場\n【中央 2】清交倶楽部 吉福、高岡病院 支援\n【小野 2】日吉ステンレス工機、ヒマワリクリニック\n【柏原 2】阪神動力機械、テクノサービス食堂\n【DB 2】姫路メタリコン福崎工場、トンボ工業\n【加西 2】播磨農業高等学校 ライスセンター、石野電気商会\n【花田 2】三松建機、安井産業\n【流通 2】パック・ミズタニ 第4ロジセンター、榎木製作所\n【加古川 2】佐野製作所、特殊電極 加古川工場\n【各1】生野：福伸電機／網干：港栄産業／高砂：三菱重工業 プラント計画部／西脇：加茂病院／社：北播磨県民局／本陣南：マルタ産業／本陣北：森川製作所／加東：長谷川鎌製作所／日鉄：阿比野建設／ダイセル：ハマダパルプ倉庫";
  const regs = keiho_pushNames_(/^配送:川元 奈々$/);
  if (dry === true) return '登録 ' + regs.length + ' 台／文 ' + body.length + ' 字';
  try { const ss = ss_(); let sh = ss.getSheetByName('配送の知らせ'); if (!sh) { sh = ss.insertSheet('配送の知らせ'); sh.appendRow(['日時', '名前', '題', '中身', 'リンク']); sh.setFrozenRows(1); }
    sh.appendRow([new Date(), name, title, body, '']); } catch (e) { console.error('配送の知らせの記録: ' + e); }
  const n = pushTo_('配送:' + name, title, body.slice(0, 120) + '…（全部は配送手帳の知らせに出ています）', '');
  Logger.log('川元さんに届いた台数：' + n);
  return n;
}
function sendKawamotoChosa20261221_dry() { Logger.log(sendKawamotoChosa20261221(true)); }
function sendKawamotoChosa20261221_send() { sendKawamotoChosa20261221(false); }


/* 2026-12-21 勝江さん：玉田さんの休み（24日か25日か）を川元 奈々さんに配送手帳の知らせで聞く（1回だけ使う） */
function sendKawamotoTamada20261221() {
  const name = '川元 奈々', title = '玉田さんの休みは24日？25日？';
  const body = '川元さん、お疲れさまです。新日鉄外の玉田さんの休みは、24日（木）と25日（金）のどちらでしょうか。シフト表は25日、エリア長LINEのメモは24日になっています。';
  try { const sh = ss_().getSheetByName('配送の知らせ'); if (sh) sh.appendRow([new Date(), name, title, body, '']); } catch (e) { console.error('配送の知らせの記録: ' + e); }
  const n = pushTo_('配送:' + name, title, body, '');
  Logger.log('川元さんに届いた台数：' + n);
}


/** 2026-12-21 点検の後片付け（勝江さんの決定・実在の人には知らせない）
 *  ①紙・表で登録済みなのに営業先リストが「訪問済み」の会社を「契約済み」に（安井産業・菱神金型・清浄野菜普及研究所。申請者の営業先で1つだけ当たったもの）
 *  ②タックスブレインの申請（261217-017）を福田さんの営業先に結び「申請中」に
 *  ③二重のタックスブレイン：星川さんの行を「見送り」にして、営業記録を福田さんの行へ寄せる（勝江さん「福田さんにまとめる」）
 *  fix1221Check＝調べるだけ、fix1221Run＝書きかえる */
function fix1221_(write) {
  const out = [], sh = eigyoSheet_(EIGYO_SHEET, EIGYO_HEAD), rows = eigyoRows_(sh);
  const find = (tanto, name) => rows.filter(r => r['営業担当'] === tanto && eigyoNorm_(r['会社名']) === eigyoNorm_(name));
  [['本多 泰成', '安井産業', '紙-3841'], ['本多 泰成', '菱神金型', '紙-3842'], ['安藤 重一', '清浄野菜普及研究所', '表-005']].forEach(([tn, nm, no]) => {
    const h = find(tn, nm);
    if (h.length !== 1) { out.push(nm + '：' + h.length + '件なので飛ばした'); return; }
    out.push(nm + '（行' + h[0]._row + '）' + h[0]['状態'] + ' → 契約済み・' + no);
    if (write) eigyoSet_(sh, h[0]._row, { '状態': '契約済み', '受付番号': no });
  });
  const fu = find('福田 和彦', 'タックスブレイン'), ho = rows.filter(r => r['営業担当'] === '星川航輝' && eigyoNorm_(r['会社名']).indexOf(eigyoNorm_('タックスブレイン')) >= 0);
  if (fu.length === 1 && ho.length === 1) {
    out.push('福田さんのタックスブレイン（行' + fu[0]._row + '）' + fu[0]['状態'] + ' → 申請中・261217-017');
    out.push('星川さんの ' + ho[0]['会社名'] + '（行' + ho[0]._row + '）' + ho[0]['状態'] + ' → 見送り（二重）');
    const ks = eigyoSheet_(KIROKU_SHEET, KIROKU_HEAD), kv = ks.getDataRange().getDisplayValues(), kh = kv[0], ci = kh.indexOf('営業先ID');
    const kr = []; kv.slice(1).forEach((r, i) => { if (r[ci] === ho[0]['営業先ID']) kr.push(i + 2); });
    out.push('営業記録 ' + kr.length + '件を福田さんの行（' + fu[0]['営業先ID'] + '）へ寄せる（営業担当は星川さんのまま）');
    if (write) {
      eigyoSet_(sh, fu[0]._row, { '状態': '申請中', '受付番号': '261217-017' });
      eigyoSet_(sh, ho[0]._row, { '状態': '見送り', 'メモ': [ho[0]['メモ'], '二重のため福田さんの行（' + fu[0]['営業先ID'] + '）にまとめた 2026-12-21'].filter(Boolean).join(' / ') });
      kr.forEach(r => ks.getRange(r, ci + 1).setValue(fu[0]['営業先ID']));
    }
  } else out.push('タックスブレイン：福田さん' + fu.length + '件・星川さん' + ho.length + '件なので飛ばした');
  Logger.log((write ? '【書きかえた】' : '【調べるだけ】') + '\n' + out.join('\n'));
}
function fix1221Check() { fix1221_(false); }
function fix1221Run() { fix1221_(true); }
