/**
 * 事務所手帳（2026-12-15 立案者：勝江さん。作る前の3つは 2026-12-14 音声その13・14・21）
 * 使う人：事務所の7人（高馬さん・大野さん・柴本さん・野崎さん・藤井さん・小林さん・秦さん）。合言葉で入る（会社のグーグルのアカウントは要らない）
 * 受け皿：クレーム（配送ミスを含む）と、営業からの新規取引の申請（事務所確認待ち・デリ登録待ち）
 * 合格：届いたら1〜2回押すだけで受けられる／「〇〇さんが処理中」がすぐ全員に出て、ほかの人は押せない（二重処理をふせぐ）
 *       ／処理中のまま10分動きがなければ、ほかの事務所の人に知らせる／止まったらすぐ分かる
 * 絶対ダメ：届いたものがだれにも気づかれず埋もれる／二重で処理する
 */
const JIMU_SHEET = '事務所の処理中', JIMU_HEAD = ['種類', '番号', '名前', '受けた時刻', '状態', '催促'];
const JIMU_STOP_MIN = 10;
// 事務所の7人。合言葉は名字のひらがな（2026-12-15 勝江さん「名字をひらがなで打ったら、それが合言葉になるようにしといて」）
const JIMU_STAFF = [['高馬', 'こうま'], ['大野', 'おおの'], ['柴本', 'しばもと'], ['野崎', 'のざき'], ['藤井', 'ふじい'], ['小林', 'こばやし'], ['秦', 'はた']];

/** 最初に1回：処理中の表を作り、事務所の7人を担当者の表に入れる（もう入っている人は飛ばす。同じ合言葉の人がほかにいたら入れずに知らせる） */
function jimuSetup() {
  clmSheet_(JIMU_SHEET, JIMU_HEAD);
  const sh = ss_().getSheetByName(STAFF_SHEET), v = sh.getDataRange().getDisplayValues().slice(1);
  const names = v.map(r => String(r[0]).replace(/\s/g, '')), codes = v.map(r => String(r[1]).trim());
  const out = [];
  JIMU_STAFF.forEach(([n, k]) => {
    if (names.some(x => x === n || x.indexOf(n) === 0)) { out.push(n + '：もう入っている'); return; }
    if (codes.indexOf(k) >= 0) { out.push(n + '：合言葉「' + k + '」をほかの人が使っているので入れていない'); return; }
    sh.appendRow([n, k, '事務所', '', '', '有効']); out.push(n + '：入れた（合言葉 ' + k + '）');
  });
  Logger.log(out.join('\n'));
  return out;
}

function jimuMe_(code) {
  const me = staffByCode_(code);
  if (!['事務所', '報告', '社長', '営業責任者'].some(r => hasRole_(me, r))) throw new Error('この画面は事務所の人が使います');
  return me;
}

function jimuHolds_() {
  const sh = clmSheet_(JIMU_SHEET, JIMU_HEAD), v = sh.getDataRange().getDisplayValues(), out = {};
  v.slice(1).forEach((r, i) => { const o = { _row: i + 2 }; JIMU_HEAD.forEach((k, j) => o[k] = r[j]); if (o['番号']) out[o['種類'] + ':' + o['番号']] = o; });
  return out;
}

function jimuShinki_() {
  const sh = sheet_();
  if (sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues(), h = v[0];
  return v.slice(1).map(r => { const o = {}; h.forEach((k, i) => o[k] = String(r[i]).replace(/^'/, '')); return o; })
    .filter(o => o['登録状況'] === '事務所確認待ち' || o['登録状況'] === 'デリ登録待ち')
    .map(o => ({ no: o['受付番号'], name: o['得意先名'], who: o['申請者'], start: o['取引開始日'], st: o['登録状況'], area: o['エリア'] || '' }));
}

/** 画面を開いたとき・30秒ごと */
function jimuInit(code) {
  const me = jimuMe_(code), holds = jimuHolds_(), hold = (k, n) => { const h = holds[k + ':' + n]; return h && h['状態'] === '処理中' ? { name: h['名前'], at: h['受けた時刻'] } : null; };
  const claims = clmRows_().filter(o => o['状態'] !== '完了').slice(-40).reverse().map(o => ({
    no: o['番号'], name: o['企業名'], kind: o['種類'], cat: o['内容'], detail: o['内容詳細'], course: o['コース'], eig: o['営業対応'], at: o['発生日時'], st: o['状態'], by: o['入れた人'], hold: hold('クレーム', o['番号'])
  }));
  const shinki = jimuShinki_().map(o => Object.assign(o, { hold: hold('新規', o.no) }));
  // 2026-12-16 勝江さん：日鉄の電話注文の入力画面は、今は大野さんの手帳だけに出す
  // 2026-12-18 勝江さん「最初に入った人の認識のまま、中のボタンは全部その人で進む。途中で聞き直さない」：行き先の全部に通行証を付ける
  let tsu = ''; try { tsu = passFor_(me); } catch (e) { console.error('通行証: ' + e); }
  const nittetsu = /大野/.test(me.name) ? 'https://script.google.com/macros/s/AKfycbyAphqqiQlrf2C2HWVT0SKAHH_whCP5MdhZt40_tWDhGpqNqZBVIPRxvr5EQovOPzL5Yw/exec?p=office' + (tsu ? '&t=' + encodeURIComponent(tsu) : '') : '';
  // 2026-12-16 公開し直したら、開きっぱなしの画面が自分で読み込み直すための印（公開のたびに変える）
  const ver = '2026-12-18a';
  return { me: me.name, ver: ver, self: APP_URL + '?page=jimu', nittetsu: nittetsu, claims: claims, shinki: shinki, kujo: clmUrl_(tsu ? { code: tsu } : me), admin: PAGES_URL + 'admin.html?k=' + encodeURIComponent(tsu || me.code || '') + '&openExternalBrowser=1' };
}

/** 「受ける」：最初に押した人だけが処理中になる */
function jimuTake(code, kind, no) {
  const me = jimuMe_(code);
  if (['クレーム', '新規'].indexOf(kind) < 0) throw new Error('種類がちがいます');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = clmSheet_(JIMU_SHEET, JIMU_HEAD), h = jimuHolds_()[kind + ':' + no];
    if (h && h['状態'] === '処理中' && h['名前'] !== me.name) throw new Error(h['名前'] + 'さんが処理中です（' + h['受けた時刻'] + 'から）');
    const row = [kind, String(no), me.name, now_(), '処理中', ''];
    if (h) sh.getRange(h._row, 1, 1, JIMU_HEAD.length).setValues([row]); else sh.appendRow(row);
    if (kind === 'クレーム') clmLog_(no, me.name, '事務所で受けた（処理中）');
  } finally { lock.releaseLock(); }
  return true;
}

/** 「終わった」：受けた本人（か、ほかの事務所の人が引き継いで）が押す */
function jimuDone(code, kind, no) {
  const me = jimuMe_(code);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = clmSheet_(JIMU_SHEET, JIMU_HEAD), h = jimuHolds_()[kind + ':' + no];
    if (!h) throw new Error('まだだれも受けていません');
    sh.getRange(h._row, JIMU_HEAD.indexOf('状態') + 1).setValue('済');
    if (kind === 'クレーム') clmLog_(no, me.name, '事務所の処理が終わった' + (h['名前'] !== me.name ? '（' + h['名前'] + 'さんの分を引き継いで）' : ''));
  } finally { lock.releaseLock(); }
  return true;
}

/** 処理中のまま10分動きがなければ、ほかの事務所の人と勝江さんに知らせる（clmRemind から1分ごと） */
function jimuRemind_() {
  const sh = clmSheet_(JIMU_SHEET, JIMU_HEAD), now = new Date();
  Object.values(jimuHolds_()).filter(h => h['状態'] === '処理中' && !h['催促']).forEach(h => {
    const t = new Date(String(h['受けた時刻']).replace(/-/g, '/'));
    if (isNaN(t) || (now - t) / 60000 < JIMU_STOP_MIN || (now - t) / 60000 > 24 * 60) return;
    sh.getRange(h._row, JIMU_HEAD.indexOf('催促') + 1).setValue(now_());
    const to = roleHolders_('事務所').filter(s => s.name !== h['名前'] && !/テスト/.test(s.name)).concat(roleHolders_('報告'));
    to.forEach(s => clmPush_(s, '【事務所手帳・止まっている】' + h['種類'] + ' ' + h['番号'] + '番\n' + h['名前'] + 'さんが処理中のまま' + JIMU_STOP_MIN + '分動きがありません。声をかけるか、引き継いでください'));
  });
}

/** 2026-12-15 勝江さん「パソコン立ち上げたら起動して普段は最小、通知が入ったら現れるように」：事務所のパソコンの見張りに、今ある札の番号だけ返す */
function jimuPing_(code) {
  const d = jimuInit(code);
  const ids = (prop_('CLM_LIVE') === '1' ? d.claims : []).map(x => 'c' + x.no) /* 2026-12-15 開始までは事務所のパソコンにクレームを出さない */.concat(d.shinki.map(x => 's' + x.no));
  return { me: d.me, ids: ids };
}




/** 2026-12-16 勝江さん「テストのやつだから全部消せ。まだクレームの運用開始はしてない」→ クレーム記録・クレーム経過・事務所の処理中の中身を、控えを取ってから消す（見出しは残す） */
function clmTestClear() {
  const ss = ss_(), out = [];
  ['クレーム記録', 'クレーム経過', '事務所の処理中', '配送ミス集計'].forEach(n => {
    const sh = ss.getSheetByName(n); if (!sh) return;
    const last = sh.getLastRow();
    const bk = n + '_控え_20261216_テスト';
    if (!ss.getSheetByName(bk)) sh.copyTo(ss).setName(bk);
    if (last > 2) sh.deleteRows(3, last - 2);
    if (last > 1) sh.getRange(2, 1, 1, sh.getMaxColumns()).clearContent();
    out.push(n + '：' + (last - 1) + '行消した（控えあり）');
  });
  CacheService.getScriptCache().removeAll(['clm_city_v1', 'clm_carea_v1']);
  Logger.log(out.join(' / '));
}

/** 2026-12-16 クロード：消したあとの確かめ（見るだけ） */
function clmTestClearCheck() { const ss = ss_(); Logger.log(['クレーム記録', 'クレーム記録_控え_20261216_テスト', 'クレーム経過', 'クレーム経過_控え_20261216_テスト', '配送ミス集計', '配送ミス集計_控え_20261216_テスト'].map(n => { const s = ss.getSheetByName(n); return n + '=' + (s ? s.getLastRow() : 'なし'); }).join(' / ') + ' / 残っているクレーム ' + clmRows_().length + '件'); }

/** 2026-12-16 クロード：営業手帳の範囲で登録してしまった「配送:テスト」の行を消す（配送の知らせを引っ越したため） */
function zzHaisouTestRowsClear() { const sh = pushSheet_(), v = sh.getDataRange().getDisplayValues(); let n = 0; for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === '配送:テスト') { sh.deleteRow(i + 1); n++; } Logger.log('消した行 ' + n + '／残り ' + (sh.getLastRow() - 1)); }

/**
 * 事務所の見える化（2026-12-17 立案者：勝江さん。朝の声その9「事務所の見える化を営業手帳の道すじと同じ時間軸に」）
 * 見る人：勝江さんだけ（勝江さん 2026-12-17 13:47「まずはおれだけ見えればいい」）。日報の画面に、同じ日の時間の帯で出す
 * 材料：ファックス（C:\scan\fax をドライブに写した FAX一覧.csv と日ごとのフォルダー）・クレーム記録・事務所の処理中
 * 決まり：事務所の人に押させない・入力を増やさない・画面や打った字は録らない（2026-12-15）
 */
const MIERU_SCAN_FOLDER = 'DRIVE_ID_HIDDEN';
function mieruOk_(me) { return !!me && String(me.name || '').replace(/\s/g, '').indexOf('勝江') === 0; }
function mieruHm_(s) { const m = String(s || '').match(/(\d{1,2}):(\d{2})/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : ''; }
function jimuMieru(code, day) {
  const me = staff_(code);
  if (!mieruOk_(me)) return null;
  day = nippoDay_(day) || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const onDay = s => nippoDay_(s) === day, ev = mieruFax_(day).concat(mieruFiles_(day));
  try {
    const sh = ss_().getSheetByName(CLM_SHEET);
    if (sh && sh.getLastRow() > 1) {
      const v = sh.getDataRange().getDisplayValues(), h = v[0];
      v.slice(1).forEach(r => {
        const o = {}; h.forEach((k, i) => o[k] = r[i]);
        const nm = (o['企業名'] || '') + (o['種類'] ? '（' + o['種類'] + '）' : '');
        if (onDay(o['発生日時'])) ev.push({ t: mieruHm_(o['発生日時']), row: 'クレーム', who: o['入れた人'] || '', what: '入れた：' + nm, kind: 'clm' });
        if (onDay(o['確認日時'])) ev.push({ t: mieruHm_(o['確認日時']), row: 'クレーム', who: o['受けた人'] || '', what: '確認：' + nm, kind: 'clm' });
        if (onDay(o['完了日時'])) ev.push({ t: mieruHm_(o['完了日時']), row: 'クレーム', who: o['受けた人'] || '', what: '完了：' + nm, kind: 'done' });
      });
    }
  } catch (e) { }
  try {
    const holds = jimuHolds_();
    Object.keys(holds).forEach(k => {
      const o = holds[k];
      if (onDay(o['受けた時刻'])) ev.push({ t: mieruHm_(o['受けた時刻']), row: o['名前'] || '事務所', who: o['名前'] || '', what: '受けた：' + o['種類'] + ' ' + o['番号'] + '（今：' + (o['状態'] || '') + '）', kind: 'jimu' });
    });
  } catch (e) { }
  const out = ev.filter(x => x.t).sort((a, b) => a.t < b.t ? -1 : a.t > b.t ? 1 : 0);
  return { day: day, ev: out, staff: JIMU_STAFF.map(s => s[0]) };
}
/** その日のファックス：FAX一覧.csv（毎晩読み取った分）＋まだ一覧に入っていない分（日ごとのフォルダーのファイル名） */
function mieruFax_(day) {
  const out = [], seen = {}, dash = day.replace(/\//g, '-');
  let faxF;
  try { const it = DriveApp.getFolderById(MIERU_SCAN_FOLDER).getFoldersByName('fax'); if (!it.hasNext()) return out; faxF = it.next(); } catch (e) { return out; }
  try {
    const fi = faxF.getFilesByName('FAX一覧.csv');
    if (fi.hasNext()) {
      const rows = Utilities.parseCsv(fi.next().getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, ''));
      rows.slice(1).forEach(r => {
        if (String(r[0]).indexOf(dash) !== 0) return;
        seen[String(r[1]).split(/[\\\/]/).pop().slice(0, 6)] = 1;
        out.push({ t: String(r[0]).slice(11, 16), row: 'ファックス', who: r[2] || '', what: (r[3] || '') + (r[7] ? '・' + r[7] : ''), kind: mieruFaxKind_(r[3]) });
      });
    }
  } catch (e) { }
  try {
    const yi = faxF.getFoldersByName(dash.slice(0, 7));
    if (yi.hasNext()) {
      const di = yi.next().getFoldersByName(dash.slice(5));
      if (di.hasNext()) {
        const fs = di.next().getFiles();
        while (fs.hasNext()) {
          const n = fs.next().getName(), m = n.match(/^(\d{2})(\d{2})(\d{2})_(.*)\.pdf$/i);
          if (!m || seen[m[1] + m[2] + m[3]]) continue;
          const parts = m[4].split('_'), kind = parts.length > 1 ? parts.pop() : '';
          const unread = parts.join('_') === '未読';
          out.push({ t: m[1] + ':' + m[2], row: 'ファックス', who: unread ? '（まだ読んでいない）' : parts.join('_'), what: unread ? '届いた（時刻は目安）' : kind, kind: unread ? 'fax' : mieruFaxKind_(kind) });
        }
      }
    }
  } catch (e) { }
  return out;
}
function mieruFaxKind_(k) { k = String(k || ''); return /注文/.test(k) ? 'order' : /広告/.test(k) ? 'ad' : 'fax'; }
/** 確かめ用（書き込みなし）：今日の分の件数をログに出す */
function mieruTest() {
  const me = sheetStaffKatsue_();
  const r = jimuMieru(me, Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'));
  const r2 = jimuMieru(me, '2026/12/16');
  Logger.log(JSON.stringify({ today: r && r.ev.length, d16: r2 && r2.ev.length, rows16: r2 && [...new Set(r2.ev.map(x => x.row))], head: r2 && r2.ev.slice(0, 3), tail: r && r.ev.slice(-3) }));
}
function sheetStaffKatsue_() {
  const v = ss_().getSheetByName(STAFF_SHEET).getDataRange().getDisplayValues();
  const r = v.find(x => String(x[0]).replace(/\s/g, '').indexOf('勝江') === 0);
  return r ? String(r[1]).trim() : '';
}

/** 事務所のファイルを直した時刻（2026-12-17 立案者：勝江さん）。会社パソコンの jimu_ugoki.ps1 が C:\scan\事務所の動き\日付.csv に置く一覧（時刻・フォルダー・ファイル名だけ。中身は読まない）を、仕事（フォルダー）ごとの行にする */
const MIERU_FILE_ROOTS = [['事務所\\', ''], ['生産\\生産指令', '生産指令'], ['生産\\製造事務', '製造事務'], ['秦さんへ', '秦さんへ']];
function mieruFiles_(day) {
  const out = [], dash = day.replace(/\//g, '-');
  try {
    const it = DriveApp.getFolderById(MIERU_SCAN_FOLDER).getFoldersByName('事務所の動き');
    if (!it.hasNext()) return out;
    const fi = it.next().getFilesByName(dash + '.csv');
    if (!fi.hasNext()) return out;
    const rows = Utilities.parseCsv(fi.next().getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, ''));
    rows.slice(1).forEach(r => {
      if (String(r[0]).indexOf(dash) !== 0) return;
      const dir = String(r[1] || '');
      const hit = MIERU_FILE_ROOTS.find(([p]) => dir.indexOf(p) === 0);
      if (!hit) return;
      let label = hit[1] || dir.slice(hit[0].length).split('\\')[0];
      out.push({ t: String(r[0]).slice(11, 16), row: 'ファイル：' + label, who: label, what: '直した：' + r[2] + '（' + dir + '）', kind: 'file' });
    });
  } catch (e) { }
  return out;
}

/** 2026-12-17 勝江さん「秦さん」：事務所手帳の名前「泰」を「秦」に直す。調べるだけ＝jimuFixHataCheck、直す＝jimuFixHata */
function jimuFixHata_(write) {
  const out = [];
  [[STAFF_SHEET, 0], [JIMU_SHEET, JIMU_HEAD.indexOf('名前')]].forEach(([name, col]) => {
    const sh = ss_().getSheetByName(name); if (!sh || sh.getLastRow() < 2) return;
    const v = sh.getRange(2, col + 1, sh.getLastRow() - 1, 1).getValues();
    v.forEach((r, i) => { if (String(r[0]).replace(/\s/g, '') === '泰') { out.push(name + ' ' + (i + 2) + '行'); if (write) sh.getRange(i + 2, col + 1).setValue('秦'); } });
  });
  Logger.log((write ? '直した：' : '直す所：') + (out.join('、') || 'なし'));
}
function jimuFixHataCheck() { jimuFixHata_(false); }
function jimuFixHata() { jimuFixHata_(true); }


/**
 * 通行証（2026-12-18 立案者：勝江さん）
 * 手帳に最初に入った時点で「だれの手帳か」は分かっている。その人のまま、中のボタンを全部進む。途中で合言葉を聞き直さない
 * 決まり：手帳から別の画面を開くボタンには、必ず passFor_(me) の通行証を付ける。受け取る画面は staff_(通行証) で本人を見分ける
 *         弾くのは「その人の役割では使えない画面」のときだけ。担当者の表で「無効」にした人の通行証は、その場で効かなくなる
 * 表「通行証」は、配送手帳・日鉄の受注の画面も読む（列の並びを変えない）
 */
const PASS_SHEET = '通行証', PASS_HEAD = ['証', '名前', '出した日', '期限', '出した所'], PASS_DAYS = 180;
function passDay_(n) { return Utilities.formatDate(new Date(Date.now() + n * 864e5), 'Asia/Tokyo', 'yyyy-MM-dd'); }
function passRows_() {
  const sh = clmSheet_(PASS_SHEET, PASS_HEAD);
  return sh.getDataRange().getDisplayValues().slice(1).map(r => ({ t: r[0], name: r[1], end: r[3] }));
}
/** その人の通行証を出す（残りが半分より長いものがあれば、同じものを使う） */
function passFor_(me) {
  if (!me || !me.name) return '';
  const cache = CacheService.getScriptCache(), key = 'tsu_for_' + me.name, hit = cache.get(key);
  if (hit) return hit;
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const keep = passDay_(PASS_DAYS / 2), old = passRows_().find(r => r.name === me.name && r.end > keep);
    let t = old && old.t;
    if (!t) {
      t = 'tsu_' + Utilities.getUuid().replace(/-/g, '');
      const sh = clmSheet_(PASS_SHEET, PASS_HEAD), row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, PASS_HEAD.length).setNumberFormat('@').setValues([[t, me.name, passDay_(0), passDay_(PASS_DAYS), '営業・事務所手帳']]);
      SpreadsheetApp.flush();
    }
    cache.put(key, t, 21600);
    return t;
  } finally { lock.releaseLock(); }
}
/** 通行証 → 担当者（無効の人・期限切れは null） */
function passWho_(t) {
  const r = passRows_().find(x => x.t === t);
  if (!r || r.end < passDay_(0)) return null;
  return staffList_().find(s => s.name === r.name) || null;
}
/** 確かめ（2026-12-18）：事務所の7人とエリア長の全員で、通行証 → 本人 → 行き先3つに通行証が付くか。でたらめな証は弾くか。証そのものはログに出さない */
function passTest() {
  const ppl = staffList_().filter(s => !/テスト/.test(s.name) && (hasRole_(s, '事務所') || hasRole_(s, 'エリア長')));
  ppl.forEach(s => {
    const t = passFor_(s), w = staff_(t); let d = '';
    if (hasRole_(s, '事務所')) { const r = jimuInit(t); d = '　手帳=' + r.me + '　クレーム=' + (r.kujo.indexOf(t) > 0 ? '付いた' : 'なし') + '　管理=' + (r.admin.indexOf(t) > 0 ? '付いた' : 'なし') + '　日鉄=' + (!r.nittetsu ? 'ボタンなし' : r.nittetsu.indexOf(t) > 0 ? '付いた' : 'なし') + '　クレーム画面=' + (clmInit(t) ? '開く' : 'だめ') + '　管理画面=' + adminList(t).me; }
    Logger.log(s.name + '（' + s.role + '） → ' + (w && w.name === s.name ? '本人' : 'だめ') + d);
  });
  Logger.log('でたらめな証 → ' + (staff_('tsu_xxxxxxxx') ? 'だめ（通った）' : '弾いた'));
}
