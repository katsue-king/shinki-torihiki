/**
 * 配送員さんの「ミスをした」（2026-12-15 勝江さんの決定・立案者：クロードの案、決めた人：勝江さん）
 * 配送手帳のボタンから開く。得意先とミスの種類を2回押すだけで、クレーム（配送ミス）として1件入り、
 * 担当の営業・担当のエリア長にすぐ知らせる。そのあとは clmRemind の流れ
 *   10分：担当にもう一度＋事務所（事務所がエリア長に電話で確かめる）／15分：ほかのエリア長全員と勝江さん
 *   30分：担当の営業が得意先へ一報（「対応を選ぶ」）していなければ催促
 * 配送員さんは合言葉を持っていないので、配送手帳のリンクに入れた鍵（スクリプトプロパティ MISS_KEY）で入る。
 */

/** 最初に1回だけ動かす：鍵を作り、配送手帳に置くリンクの元を返す */
function clmMissSetup() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('MISS_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 16); p.setProperty('MISS_KEY', k); }
  clmSheet_(CLM_SHEET, CLM_HEAD); // 「催促3」の列を足す
  const url = APP_URL + '?page=miss&k=' + k + '&course=（コース名）&who=（配送員さんの名前）';
  Logger.log(url);
  return url;
}

function clmMissKey_(k) {
  const want = prop_('MISS_KEY');
  if (!want || String(k || '') !== want) throw new Error('このリンクは使えません。配送手帳から開き直してください');
}

function clmMissCourseKey_(c) {
  return String(c || '').normalize('NFKC').replace(/\s/g, '').replace(/\((夕|土|日|土夕|日夕)\)/g, '').replace(/コース$/, '');
}

/** 画面を開いたとき：そのコースの得意先（デリの順番）とミスの種類 */
function clmMissInit(k, course) {
  clmMissKey_(k);
  const want = clmMissCourseKey_(course), all = clmCustRows_();
  let list = all.filter(r => clmMissCourseKey_(r.c) === want);
  if (!list.length && want) list = all.filter(r => clmMissCourseKey_(r.c).indexOf(want) >= 0 || want.indexOf(clmMissCourseKey_(r.c)) >= 0);
  const seen = {};
  const cust = list.filter(r => !seen[r.n] && (seen[r.n] = 1)).map(r => ({ n: r.n, cd: r.cd, c: r.c }));
  const courses = [];
  if (!cust.length) all.forEach(r => { if (r.c && courses.indexOf(r.c) < 0) courses.push(r.c); });
  return { cust: cust, cats: CLM_CATS['配送ミス'], courses: courses };
}

/** 2回押したら入る */
function clmMissSave(k, d) {
  clmMissKey_(k); d = d || {};
  const cat = String(d.cat || ''); if (CLM_CATS['配送ミス'].indexOf(cat) < 0) throw new Error('ミスの種類を選んでください');
  const name = String(d.name || '').trim().slice(0, 30) || '配送員';
  const row = clmCustRows_().find(r => r.n === String(d.cust || '') && (!d.cd || String(r.cd) === String(d.cd)));
  if (!row) throw new Error('得意先を選んでください');
  const ci = clmCity_(row.ad) || clmDeliCity_()[String(row.cd).split('-')[0]] || '';
  const sales = clmSales_();
  let eig = clmAreaMap_()[ci] || '';
  if (sales.indexOf(eig) < 0) eig = (roleHolders_('営業責任者').filter(s => !/テスト/.test(s.name))[0] || {}).name || sales[0] || '';
  const area = clmAreaOf_(row.c) || 'その他';
  const detail = '配送員の ' + name + ' さんが自分で気づいて、配送手帳の「ミスをした」から入れました（' + (String(d.course || '') || row.c) + '）';
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let o;
  try {
    const sh = clmSheet_(CLM_SHEET, CLM_HEAD), rows = clmRows_();
    // 同じ人が同じ得意先・同じ種類を5分以内に2回押したら、2件目は入れない（押し間違い・二度押しよけ）
    const dup = rows.slice(-30).find(r => r['企業名'] === row.n && r['内容'] === cat && r['入れた人'] === name + '（配送員）' && (new Date() - new Date(String(r['発生日時']).replace(/-/g, '/'))) / 60000 < 5);
    if (dup) return { no: dup['番号'], dup: true };
    const no = rows.reduce((m, r) => Math.max(m, Number(r['番号']) || 0), 0) + 1;
    o = { '番号': no, '発生日時': now_(), '種類': '配送ミス', '営業対応': eig, '企業名': row.n, '得意先CD': String(row.cd || ''), 'コース': row.c, 'エリア': area,
      '内容': cat, '内容詳細': detail, '入れた人': name + '（配送員）', '状態': '未確認', '確認日時': '', 'とった対応': '', '結果': '', '完了日時': '', '催促': '', '受けた人': '', '現物の所在': '', '現物の係': '', '現物催促': '', '現物リンク': '', '写真': '' };
    sh.appendRow(CLM_HEAD.map(key => o[key] === undefined ? '' : o[key]));
    clmLog_(no, name + '（配送員）', '入れた：配送ミス・' + cat + '（担当 ' + eig + '・配送手帳から）');
  } finally { lock.releaseLock(); }
  clmNotify_(o, '', '【緊急・配送ミス】' + o['企業名'] + '\n配送ミス・' + cat + '\nコース：' + o['コース'] + '（' + area + '）\n担当の営業：' + eig + '（30分以内に得意先へ一報）\n' + detail);
  return { no: o['番号'], eig: eig, area: area };
}

/** 試し（画面を使わずに動きを見る。入れた試しの行は「【テスト】」の得意先名で残るので消してよい） */
function clmMissTest() {
  const k = prop_('MISS_KEY'); if (!k) throw new Error('先に clmMissSetup を動かしてください');
  const r = clmCustRows_()[0];
  const init = clmMissInit(k, r.c);
  Logger.log('コース ' + r.c + ' の得意先 ' + init.cust.length + '件、種類 ' + init.cats.join('・'));
  return init.cust.length;
}

/** 2026-12-17 勝江さん（帰りの学びで決めた）：ミスを送ったあとに原因を1つ選ぶ。「うっかり」はどこで気づかなかったかをもう1回だけ。
 *  責めるためではなく、仕組みを直すための記録。知らせ（clmMissSave）は先に飛ばすので、原因を押さずに閉じてもミスは入る */
const MISS_WHY = ['急いでいた', '知らなかった', 'うっかり'], MISS_WHERE = ['積み込みの時', '配る時', '回収の時'];
const MISS_WHY_SHEET = 'ミスの原因', MISS_WHY_HEAD = ['日時', '番号', '入れた人', '得意先', 'コース', 'ミスの種類', '原因', 'どこで'];
function clmMissWhy(k, d) {
  clmMissKey_(k); d = d || {};
  const why = String(d.why || ''); if (MISS_WHY.indexOf(why) < 0) throw new Error('原因を選んでください');
  const where = why === 'うっかり' ? String(d.where || '') : '';
  if (why === 'うっかり' && MISS_WHERE.indexOf(where) < 0) throw new Error('どこで気づかなかったかを選んでください');
  const no = Number(d.no) || 0;
  const row = clmRows_().find(r => Number(r['番号']) === no);
  if (!row) throw new Error('さっきのミスが見つかりません。もう一度「ミスをした」から入れてください');
  const sh = clmSheet_(MISS_WHY_SHEET, MISS_WHY_HEAD);
  const done = sh.getLastRow() > 1 && sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().some(v => Number(v[0]) === no);
  if (done) return { ok: true, dup: true };
  sh.appendRow([now_(), no, row['入れた人'], row['企業名'], row['コース'], row['内容'], why, where]);
  clmLog_(no, row['入れた人'], '原因：' + why + (where ? '（' + where + '）' : ''));
  return { ok: true };
}
