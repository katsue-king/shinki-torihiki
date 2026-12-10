/* ===== 勝ち負けボード：中心の決まり（画面とサーバーで同じものを使う） =====
 * db = { settings:{会社名,単位,原価率,目標,業種}, staff:[{名前,暗証番号,管理者}], rivals:[名前], reasons:[名前], records:[{ID,種類,日付,担当,得意先,相手,単価,数量,理由,メモ,登録日時,登録者}] }
 * req = { op, pin, data }  返り値 = { result, changed } */
var KM_PRESETS = {
  '弁当・給食の配達': { 単位: '食', 原価率: 40, 理由: ['味・献立に飽きた', '値段が高い', '他社が安い', '配達の時間・ミス', '人が減った・やめた', '会社の移転・閉鎖', 'その他'], 相手: ['自分で用意（自弁）', '社員食堂', 'コンビニ・店'] },
  'ルート営業（おしぼり・水・リネンなど）': { 単位: '件', 原価率: 50, 理由: ['値段が高い', '他社が安い', 'サービス・対応の不満', '使う量が減った', '会社の移転・閉鎖', 'その他'], 相手: ['使わなくなった'] },
  '営業のいる会社（ほか）': { 単位: '件', 原価率: 50, 理由: ['値段が高い', '他社に乗りかえ', '対応の不満', '必要なくなった', '会社の移転・閉鎖', 'その他'], 相手: ['使わなくなった'] }
};
function kmCore(db, req) {
  var op = req.op, d = req.data || {}, changed = false;
  var nowStr = function () { var t = new Date(Date.now() + 9 * 3600000); return t.toISOString().slice(0, 16).replace('T', ' '); };
  var clean = function (v, n) { v = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 60); return /^[=+\-@]/.test(v) ? "'" + v : v; };
  var num = function (v) { var x = Number(String(v == null ? '' : v).replace(/[^\d.\-]/g, '')); return isFinite(x) ? x : 0; };
  var day = function (v) { var m = String(v || '').match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/); return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : ''; };
  if (!db.staff.length) {
    if (op === 'state') return { result: { setup: true, presets: Object.keys(KM_PRESETS) } };
    if (op !== 'setup') throw new Error('はじめの設定がまだです');
    var name = clean(d.管理者, 20), pin = String(d.暗証番号 || '').replace(/\D/g, '');
    if (!clean(d.会社名, 40)) throw new Error('会社名を入れてください');
    if (!name) throw new Error('管理者の名前を入れてください');
    if (pin.length < 4) throw new Error('暗証番号は4けた以上の数字にしてください');
    var pr = KM_PRESETS[d.業種] || KM_PRESETS['営業のいる会社（ほか）'];
    db.settings = { 会社名: clean(d.会社名, 40), 業種: d.業種 || '', 単位: pr.単位, 原価率: pr.原価率, 目標: 0 };
    db.staff = [{ 名前: name, 暗証番号: pin, 管理者: true }];
    db.reasons = pr.理由.slice(); db.rivals = pr.相手.slice();
    return { result: { ok: true }, changed: true };
  }
  var me = null;
  db.staff.forEach(function (s) { if (String(s.暗証番号) === String(req.pin || '').replace(/\D/g, '') && String(req.pin || '').length >= 4) me = s; });
  if (!me) throw new Error('暗証番号がちがいます');
  var admin = !!me.管理者;
  var mine = function (r) { return admin || r.担当 === me.名前; };
  if (op === 'state') {
    return { result: {
      me: { 名前: me.名前, 管理者: admin }, settings: db.settings, rivals: db.rivals, reasons: db.reasons,
      staff: admin ? db.staff.map(function (s) { return { 名前: s.名前, 管理者: !!s.管理者, 暗証番号: s.暗証番号 }; }) : [{ 名前: me.名前 }],
      records: db.records.filter(mine)
    } };
  }
  if (op === 'save') {
    var rec = {
      ID: d.ID || ('R' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6)),
      種類: d.種類 === 'アウト' ? 'アウト' : 'イン', 日付: day(d.日付), 担当: admin ? clean(d.担当, 20) : me.名前,
      得意先: clean(d.得意先, 50), 相手: clean(d.相手, 30) || '不明', 単価: num(d.単価), 数量: num(d.数量),
      理由: clean(d.理由, 30), メモ: clean(d.メモ, 200), 登録日時: nowStr(), 登録者: me.名前
    };
    if (!rec.日付) throw new Error('日付を入れてください');
    if (!rec.得意先) throw new Error('得意先の名前を入れてください');
    if (!(rec.数量 > 0)) throw new Error('数を入れてください');
    if (!rec.担当) rec.担当 = me.名前;
    var i = -1; db.records.forEach(function (r, k) { if (r.ID === rec.ID) i = k; });
    if (i >= 0) { if (!mine(db.records[i])) throw new Error('この記録は直せません'); db.records[i] = rec; } else db.records.push(rec);
    if (rec.相手 && db.rivals.indexOf(rec.相手) < 0 && rec.相手 !== '不明' && rec.相手 !== 'なし') db.rivals.push(rec.相手);
    return { result: rec, changed: true };
  }
  if (op === 'del') {
    var j = -1; db.records.forEach(function (r, k) { if (r.ID === d.ID) j = k; });
    if (j < 0) throw new Error('見つかりません');
    if (!mine(db.records[j])) throw new Error('この記録は消せません');
    db.records.splice(j, 1);
    return { result: { ok: true }, changed: true };
  }
  if (!admin) throw new Error('管理者だけができます');
  if (op === 'settings') {
    var s = d.settings || {};
    db.settings = { 会社名: clean(s.会社名, 40) || db.settings.会社名, 業種: db.settings.業種 || '', 単位: clean(s.単位, 4) || db.settings.単位, 原価率: Math.max(0, Math.min(100, num(s.原価率))), 目標: Math.max(0, num(s.目標)) };
    if (d.staff) {
      var st = d.staff.map(function (x) { return { 名前: clean(x.名前, 20), 暗証番号: String(x.暗証番号 || '').replace(/\D/g, ''), 管理者: !!x.管理者 }; }).filter(function (x) { return x.名前; });
      st.forEach(function (x) { if (x.暗証番号.length < 4) throw new Error(x.名前 + ' さんの暗証番号は4けた以上の数字にしてください'); });
      var pins = {}; st.forEach(function (x) { if (pins[x.暗証番号]) throw new Error('同じ暗証番号の人がいます（' + x.名前 + '）'); pins[x.暗証番号] = 1; });
      if (!st.some(function (x) { return x.管理者; })) throw new Error('管理者を1人以上にしてください');
      db.staff = st;
    }
    if (d.rivals) db.rivals = d.rivals.map(function (x) { return clean(x, 30); }).filter(Boolean);
    if (d.reasons) db.reasons = d.reasons.map(function (x) { return clean(x, 30); }).filter(Boolean);
    return { result: { ok: true }, changed: true };
  }
  if (op === 'import') {
    var n = 0, seq = 0, skip = 0, have = {};
    db.records.forEach(function (r) { have[r.種類 + '|' + r.日付 + '|' + r.得意先] = 1; });
    (d.rows || []).forEach(function (x) {
      var r = { ID: 'R' + Date.now().toString(36) + (seq++) + Math.random().toString(36).slice(2, 5), 種類: x.種類 === 'アウト' ? 'アウト' : 'イン', 日付: day(x.日付), 担当: clean(x.担当, 20) || '不明', 得意先: clean(x.得意先, 50), 相手: clean(x.相手, 30) || '不明', 単価: num(x.単価), 数量: num(x.数量), 理由: clean(x.理由, 30), メモ: clean(x.メモ, 200), 登録日時: nowStr(), 登録者: me.名前 + '（取り込み）' };
      if (!r.日付 || !r.得意先 || !(r.数量 > 0)) { skip++; return; }
      var k = r.種類 + '|' + r.日付 + '|' + r.得意先; if (have[k]) { skip++; return; } have[k] = 1;
      db.records.push(r); n++;
      if (r.相手 && db.rivals.indexOf(r.相手) < 0 && r.相手 !== '不明' && r.相手 !== 'なし') db.rivals.push(r.相手);
    });
    return { result: { 件数: n, 飛ばした: skip }, changed: n > 0 };
  }
  throw new Error('使えない操作です');
}

/* 勝ち負けボード（サーバー側）。このスプレッドシートが会社ごとのデータの置き場所。
 * 使い方：このスプレッドシートを「コピーを作成」→ 拡張機能 → Apps Script → デプロイ → 新しいデプロイ（ウェブアプリ・自分として実行・全員）→ 出たアドレスを開く。 */
var KM_SHEETS = {
  設定: ['項目', '値'],
  担当: ['名前', '暗証番号', '管理者'],
  相手: ['名前'],
  理由: ['名前'],
  記録: ['ID', '種類', '日付', '担当', '得意先', '相手', '単価', '数量', '理由', 'メモ', '登録日時', '登録者']
};
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('勝ち負けボード')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function kmSheet_(name) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, KM_SHEETS[name].length).setValues([KM_SHEETS[name]]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function kmRows_(name) { var v = kmSheet_(name).getDataRange().getValues(); return v.slice(1).filter(function (r) { return r.join('') !== ''; }); }
function kmLoad_() {
  var st = {}; kmRows_('設定').forEach(function (r) { st[r[0]] = r[1]; });
  var day = function (v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd') : String(v || ''); };
  return {
    settings: { 会社名: String(st.会社名 || ''), 業種: String(st.業種 || ''), 単位: String(st.単位 || '件'), 原価率: Number(st.原価率) || 0, 目標: Number(st.目標) || 0 },
    staff: kmRows_('担当').map(function (r) { return { 名前: String(r[0]), 暗証番号: String(r[1]), 管理者: r[2] === true || String(r[2]) === '○' || String(r[2]).toUpperCase() === 'TRUE' }; }).filter(function (s) { return s.名前; }),
    rivals: kmRows_('相手').map(function (r) { return String(r[0]); }).filter(String),
    reasons: kmRows_('理由').map(function (r) { return String(r[0]); }).filter(String),
    records: kmRows_('記録').map(function (r) { return { ID: String(r[0]), 種類: String(r[1]), 日付: day(r[2]), 担当: String(r[3]), 得意先: String(r[4]), 相手: String(r[5]), 単価: Number(r[6]) || 0, 数量: Number(r[7]) || 0, 理由: String(r[8]), メモ: String(r[9]), 登録日時: String(r[10]), 登録者: String(r[11]) }; }).filter(function (r) { return r.ID; })
  };
}
function kmWrite_(name, rows) {
  var sh = kmSheet_(name), w = KM_SHEETS[name].length, last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, w).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, w).setValues(rows);
}
function kmSave_(db) {
  var s = db.settings;
  kmWrite_('設定', [['会社名', s.会社名], ['業種', s.業種], ['単位', s.単位], ['原価率', s.原価率], ['目標', s.目標]]);
  kmWrite_('担当', db.staff.map(function (x) { return [x.名前, "'" + x.暗証番号, x.管理者 ? '○' : '']; }));
  kmWrite_('相手', db.rivals.map(function (x) { return [x]; }));
  kmWrite_('理由', db.reasons.map(function (x) { return [x]; }));
  kmWrite_('記録', db.records.map(function (r) { return [r.ID, r.種類, r.日付, r.担当, r.得意先, r.相手, r.単価, r.数量, r.理由, r.メモ, r.登録日時, r.登録者]; }));
}
/** 画面から呼ぶ入り口。暗証番号を何度もまちがえたら10分止める */
function api(req) {
  req = req || {};
  var cache = CacheService.getScriptCache(), bad = Number(cache.get('km_bad') || 0);
  if (bad >= 10) throw new Error('暗証番号のまちがいが続いたので、10分ほど待ってからもう一度入れてください');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var db = kmLoad_(), out;
    try { out = kmCore(db, req); }
    catch (e) { if (/暗証番号がちがいます/.test(e.message)) cache.put('km_bad', String(bad + 1), 600); throw e; }
    if (out.changed) kmSave_(db);
    return JSON.parse(JSON.stringify(out.result));
  } finally { lock.releaseLock(); }
}
