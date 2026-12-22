/**
 * 購入かんばん 便別集計 — 受け取り用 GAS（ver 2026-12-22c）
 *
 * できること
 *   ① タブレットから届いた Excel を Googleドライブに保存して、Gmail で送る（前の版と同じ）
 *   ② 日ごとのデータ（振出し・入荷確認）をドライブに保存する（action: 'save'）
 *   ③ 日ごとのデータを返す（action: 'get'）… 事務所のPC（閲覧専用）・別のタブレット用
 *      2026-12-17b：複数のタブレットの分を足し合わせて保存する（上書きしない）。版（ver）が同じなら中身を返さない（5秒ごとの確認を軽くする）
 *   ④ カレンダー用に、日ごとの枚数などの一覧と休日を返す（action: 'list'）
 *   ⑤ 休日を保存する（action: 'hol'）… タブレットの⚙設定のカレンダーで押した日
 *   ⑥ 入荷確認の予実を、スプレッドシート「入荷予実」に1行ずつためる（②のときに一緒に書く）
 *   ⑦ 2026-12-22：手書きの「引取実績」の紙の写真を Gemini（GoogleのAI）で読み、その日の列の枚数を返す（action: 'ocr'）
 *      写真はドライブの「購入かんばん便別集計／入荷の紙」に残す（あとで確かめられるように）
 *      ※ Gemini の APIキーは、このファイルには書かない。Apps Script の「プロジェクトの設定」→「スクリプト プロパティ」に
 *        プロパティ GEMINI_KEY ＝ APIキー を追加する（公開リポジトリに載せないため）
 *
 * データの置き場所：マイドライブ／購入かんばん便別集計／データ／2026-12-16.json（1日1ファイル）
 *                   マイドライブ／購入かんばん便別集計／入荷予実（スプレッドシート）
 *
 * ▼ 最初にここだけ変える ▼
 *   ※公開リポジトリには本物の合言葉・アドレスを書かない。Apps Script に貼ってから書きかえる。
 */
const SETTING = {
  KEY: 'ここに合言葉',                    // タブレット・事務所PCの設定と同じ文字にする（推測されにくいものに）
  DEFAULT_TO: 'ここに送り先@itsuwa-ss.co.jp', // タブレットで送り先が空欄のときの送り先
  ALLOWED_DOMAIN: 'itsuwa-ss.co.jp',      // この会社のアドレスにしか送らない（外部へ漏れない）
  FOLDER_NAME: '購入かんばん便別集計',     // マイドライブに自動で作るフォルダ名
  DATA_FOLDER: 'データ',                   // 上のフォルダの中に作る、日ごとのデータのフォルダ名
  EXTRA_TO: [],     // 社外でも送ってよいアドレス（試験用。終わったら [] に戻す）
  HOLIDAYS: '2026-12-26〜2027-01-05',      // 休日の初めの値（タブレットの⚙設定で押して変えると、そちらが使われる）
  SHEET_NAME: '入荷予実',                  // 予実をためるスプレッドシートの名前
  GEMINI_MODEL: 'gemini-3.5-flash-lite',   // 手書きの紙を読むAIのモデル（使えなくなったら新しい名前に変える。2026-12-22：2.5-flash は新しい利用者に使えなくなった）
  PHOTO_FOLDER: '入荷の紙',                 // 撮った紙の写真を残すフォルダ名
};
const VER = '2026-12-22c';

function doGet(e) {
  // 接続テスト用
  return json_({ ok: true, ver: VER });
}

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.key !== SETTING.KEY) return json_({ ok: false, error: '合言葉がちがいます' });
    if (p.action === 'save') return json_(saveDay_(p));
    if (p.action === 'get')  return json_(getDay_(p.date, p.since));
    if (p.action === 'list') return json_(listDays_());
    if (p.action === 'ocr')  return json_(ocr_(p));
    if (p.action === 'hol') {
      PropertiesService.getScriptProperties().setProperty('hol', String(p.hol || '').slice(0, 8000));
      return json_({ ok: true });
    }
    return json_(sendMail_(p));                       // action なし＝Excel の保存・メール（前の版と同じ）
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- ① Excel をドライブに保存してメール ---------- */
function sendMail_(p) {
  if (!p.base64 || !p.filename) return { ok: false, error: 'データがありません' };

  // 送り先チェック（社内アドレス＋許可したアドレスだけ）
  const extra = SETTING.EXTRA_TO.map(a => a.toLowerCase());
  const to = String(p.to || SETTING.DEFAULT_TO).split(/[,、\s]+/).filter(String);
  const bad = to.filter(a => !a.toLowerCase().endsWith('@' + SETTING.ALLOWED_DOMAIN)
                          && !extra.includes(a.toLowerCase()));
  if (!to.length || bad.length) return { ok: false, error: '送り先が社外です：' + bad.join(',') };

  const blob = Utilities.newBlob(
    Utilities.base64Decode(p.base64),
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    String(p.filename).replace(/[\\/:*?"<>|]/g, '_'));
  const file = folder_().createFile(blob);

  const binTxt = p.bin ? `${p.bin}便終了時点` : '';
  const subject = `【購入かんばん便別集計】${p.date}　${binTxt}　${p.count}枚`;
  const body =
    `購入かんばん便別集計を送ります。（その時点までの全便の表）\nQRの元データはExcelの2枚目「読取データ」にあります。\n\n` +
    `作業日：${p.date}\n送った時点：${binTxt}\n品番数：${p.parts}\nかんばん枚数：${p.count}\n\n` +
    `ドライブ保存先：${file.getUrl()}\n\n※このメールは自動送信です。`;
  GmailApp.sendEmail(to.join(','), subject, body, {
    attachments: [blob],
    name: '購入かんばん便別集計',
  });
  return { ok: true, url: file.getUrl() };
}

/* ---------- ② 日ごとのデータを保存（del: true なら消す） ---------- */
function saveDay_(p) {
  const date = p.del ? p.date : (p.day && p.day.date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) return { ok: false, error: '日付がちがいます' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);                               // 同時に2つ届いても、順番に書く
  try {
    const name = date + '.json';
    const folder = dataFolder_();
    const files = folder.getFilesByName(name);
    const props = PropertiesService.getScriptProperties();
    if (p.del) {
      while (files.hasNext()) files.next().setTrashed(true);
      props.deleteProperty('d:' + date);
      CacheService.getScriptCache().put('v:' + date, 'none', 21600);
      if (props.getProperty('h:' + date)) { writeArrSheet_(date, []); props.deleteProperty('h:' + date); }
      return { ok: true, del: true };
    }
    // 2026-12-17b：今ドライブにある分と、届いた分を足し合わせる（2台で読んでも消えない）
    let old = null, file = null;
    if (files.hasNext()) {
      file = files.next();
      while (files.hasNext()) files.next().setTrashed(true);   // 同じ名前が2つあれば1つにする
      try { old = JSON.parse(file.getBlob().getDataAsString('UTF-8')); } catch (e) { old = null; }
    }
    const day = mergeDay(old || {}, p.day);
    delete day.cur;                                     // 選んでいる便は端末ごと
    day.savedAt = new Date().toISOString();
    day.ver = String(Date.now());
    day.sum = sumOf_(day);
    const text = JSON.stringify(day);
    if (file) file.setContent(text); else folder.createFile(name, text, MimeType.PLAIN_TEXT);
    CacheService.getScriptCache().put('v:' + date, day.ver, 21600);
    // カレンダー用の一覧（枚数・未送信・入荷の入力・差）。大きすぎるときは差を外す
    let sum = JSON.stringify(day.sum || {});
    if (sum.length > 8000) { const s = Object.assign({}, day.sum); delete s.df; sum = JSON.stringify(s); }
    props.setProperty('d:' + date, sum);
    // 入荷確認の予実をスプレッドシートへ（中身が変わったときだけ書きかえる）
    if (Array.isArray(p.arrList)) {
      const h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(p.arrList), Utilities.Charset.UTF_8));
      if (props.getProperty('h:' + date) !== h) { writeArrSheet_(date, p.arrList); props.setProperty('h:' + date, h); }
    }
    return { ok: true, at: day.savedAt, ver: day.ver, day: day };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- ③ 日ごとのデータを返す ---------- */
function getDay_(date, since) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) return { ok: false, error: '日付がちがいます' };
  const cache = CacheService.getScriptCache();
  const v = cache.get('v:' + date);
  if (since && v && since === v) return { ok: true, same: true, ver: v };   // 変わっていない（中身は送らない）
  const files = dataFolder_().getFilesByName(date + '.json');
  if (!files.hasNext()) { cache.put('v:' + date, 'none', 21600); return { ok: true, day: null, ver: 'none' }; }
  const day = JSON.parse(files.next().getBlob().getDataAsString('UTF-8'));
  const ver = day.ver || day.savedAt || 'old';
  cache.put('v:' + date, ver, 21600);
  return { ok: true, day: day, ver: ver };
}

/* カレンダー用の一覧（タブレットの daySum と同じ中身）：n=枚数 u=未送信あり a=入荷の入力マス数 df=品番ごとの差 */
function sumOf_(d) {
  const o = { n: d.scans.length, u: 0 };
  const cnt = {}; d.scans.forEach(function (s) { cnt[s.b] = (cnt[s.b] || 0) + 1; });
  Object.keys(cnt).forEach(function (b) { if (!(d.sent[b] && d.sent[b].n === cnt[b])) o.u = 1; });
  let a = 0; const act = (d.arr && d.arr.act) || {};
  Object.keys(act).forEach(function (p) { a += Object.keys(act[p]).length; });
  if (a) { o.a = a; if (d.arr.df && Object.keys(d.arr.df).length) o.df = d.arr.df; }
  return o;
}

/* ---------- 複数タブレットのデータを足し合わせる（2026-12-17b）----------
   タブレットとGASで同じ中身の関数。どちらが先に届いても、同じ結果になる。
   ・scans / ng：id ごとに足し合わせる。del（取り消した id）に入っているものは消す
   ・同じQR、または同じ「品番＋オーダー＋枝番」が2台で読まれたら、先に読んだ1枚だけ残し、あとの分は異常の記録へ
   ・sent（便ごとの送信記録）：便ごとに新しい方
   ・arr（入荷確認）：あとから入力した方（arrTs が大きい方） */
function mergeDay(a, b) {
  a = a || {}; b = b || {};
  const sid = function (s) { return s.id || ('q:' + s.q); };
  const nid = function (n) { return n.id || ('n:' + n.t + '|' + n.msg + '|' + (n.p || '')); };
  const del = {};
  (a.del || []).concat(b.del || []).forEach(function (x) { del[x] = 1; });
  const sm = {};
  (a.scans || []).concat(b.scans || []).forEach(function (s) { const k = sid(s); if (!del[k] && !sm[k]) sm[k] = s; });
  const all = Object.keys(sm).map(function (k) { return sm[k]; });
  all.sort(function (x, y) { return ((x.ts || 0) - (y.ts || 0)) || (sid(x) < sid(y) ? -1 : sid(x) > sid(y) ? 1 : 0); });
  const seenQ = {}, seenE = {}, scans = [], dupNg = [];
  all.forEach(function (s) {
    const ek = s.e ? (s.p + '|' + s.o + '|' + s.e) : '';
    const first = seenQ[s.q] || (ek && seenE[ek]);
    if (first) {
      dupNg.push({ id: 'dup:' + sid(s), t: s.t, b: s.b, p: s.p, q: s.q, by: s.by || '',
        msg: '別のタブレットと二重読み（' + first.b + '便で先に読まれていました。数に入れていません）' });
      return;
    }
    seenQ[s.q] = s; if (ek) seenE[ek] = s; scans.push(s);
  });
  const nm = {};
  (a.ng || []).concat(b.ng || [], dupNg).forEach(function (n) { const k = nid(n); if (!del[k] && !nm[k]) nm[k] = n; });
  const ng = Object.keys(nm).map(function (k) { return nm[k]; });
  ng.sort(function (x, y) { return String(x.t) < String(y.t) ? -1 : String(x.t) > String(y.t) ? 1 : 0; });
  const sent = {};
  [a.sent || {}, b.sent || {}].forEach(function (S) {
    Object.keys(S).forEach(function (k) { if (!sent[k] || (S[k].ts || 0) > (sent[k].ts || 0)) sent[k] = S[k]; });
  });
  const out = {};
  Object.keys(b).forEach(function (k) { out[k] = b[k]; });
  Object.keys(a).forEach(function (k) { out[k] = a[k]; });
  out.date = a.date || b.date;
  out.scans = scans; out.ng = ng; out.sent = sent; out.del = Object.keys(del);
  const ta = a.arrTs || 0, tb = b.arrTs || 0;
  if (tb > ta || (tb === ta && !a.arr && b.arr)) { out.arr = b.arr; out.arrTs = tb; } else { out.arr = a.arr; out.arrTs = ta; }
  if (!out.arr) delete out.arr;
  return out;
}


/* ---------- ④ カレンダー用の一覧 ---------- */
function listDays_() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const idx = {};
  Object.keys(all).forEach(k => {
    if (k.indexOf('d:') === 0) { try { idx[k.slice(2)] = JSON.parse(all[k]); } catch (e) {} }
  });
  const hol = PropertiesService.getScriptProperties().getProperty('hol');
  return { ok: true, idx: idx, hol: hol === null ? SETTING.HOLIDAYS : hol };
}

/* ---------- ⑥ 入荷予実のスプレッドシート ----------
   1行＝入荷日×便×品番。その日の行を消して、新しい行を書き直す（入力を直しても行がふえない）。
   列：入荷日・振出し日・便・品番・予定・実績・差・理由・予定外・更新 */
const ARR_HEAD = ['入荷日', '振出し日', '便', '品番', '予定', '実績', '差（実績−予定）', '理由', '予定外', '更新'];
function writeArrSheet_(date, list) {
  const sh = arrSheet_();
  const last = sh.getLastRow();
  let keep = [];
  if (last > 1) keep = sh.getRange(2, 1, last - 1, ARR_HEAD.length).getValues().filter(r => String(r[0]) !== date);
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm');
  const add = list.map(r => [r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8] ? '予定外' : '', now]);
  const all = keep.concat(add).sort((a, b) => String(a[0]).localeCompare(String(b[0])) || (a[2] - b[2]) || String(a[3]).localeCompare(String(b[3])));
  if (last > 1) sh.getRange(2, 1, last - 1, ARR_HEAD.length).clearContent().setBackground(null);
  if (all.length) {
    sh.getRange(2, 1, all.length, ARR_HEAD.length).setValues(all);
    // 予定外は黄色、足りない（差がマイナス）は赤
    const bg = all.map(r => { const c = r[8] ? '#fff2cc' : (typeof r[6] === 'number' && r[6] < 0 ? '#fde8e8' : null); return ARR_HEAD.map(() => c); });
    sh.getRange(2, 1, all.length, ARR_HEAD.length).setBackgrounds(bg);
  }
}
function arrSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('arrSheetId');
  if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return SpreadsheetApp.openById(id).getSheets()[0]; } catch (e) {} }
  const ss = SpreadsheetApp.create(SETTING.SHEET_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(folder_());
  const sh = ss.getSheets()[0];
  sh.setName('予実');
  sh.getRange(1, 1, 1, ARR_HEAD.length).setValues([ARR_HEAD]).setFontWeight('bold').setBackground('#d9e1f2');
  sh.getRange('A:B').setNumberFormat('@');           // 日付は文字のまま（2026-12-17）
  sh.setFrozenRows(1);
  props.setProperty('arrSheetId', ss.getId());
  return sh;
}

/* ---------- フォルダ ---------- */
function folder_() {
  const it = DriveApp.getFoldersByName(SETTING.FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(SETTING.FOLDER_NAME);
}
function dataFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('dataFolderId');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const top = folder_();
  const it = top.getFoldersByName(SETTING.DATA_FOLDER);
  const f = it.hasNext() ? it.next() : top.createFolder(SETTING.DATA_FOLDER);
  props.setProperty('dataFolderId', f.getId());
  return f;
}

/* ---------- ⑦ 手書きの「引取実績」の紙を読む（2026-12-22） ----------
   表のつくり：左に便（1便〜10便）、各便に品番が5行（印刷）。上に日付 1〜31。マスに手書きでかんばんの枚数。
   その日の列だけを読み、便×品番ごとに {bin, part, n（空欄は null）, sure（迷ったら false）, memo} を返す。 */
function ocr_(p) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!apiKey) return { ok: false, error: 'GEMINI_KEY が未設定です（Apps Script の「プロジェクトの設定」→「スクリプト プロパティ」に GEMINI_KEY を追加）' };
  const day = parseInt(p.day, 10);
  if (!(day >= 1 && day <= 31) || !p.image) return { ok: false, error: '日付か写真がありません' };
  const bytes = Utilities.base64Decode(p.image);
  // 写真を残す（どの写真から読んだか、あとで確かめられるように）
  let photo = '';
  try {
    const top = folder_(), it = top.getFoldersByName(SETTING.PHOTO_FOLDER);
    const f = it.hasNext() ? it.next() : top.createFolder(SETTING.PHOTO_FOLDER);
    const name = String(p.date || '').replace(/[^0-9-]/g, '') + '_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'HHmmss') + '.jpg';
    photo = f.createFile(Utilities.newBlob(bytes, 'image/jpeg', name)).getUrl();
  } catch (e) {}
  const parts = Array.isArray(p.parts) ? p.parts.slice(0, 40).join('、') : '';
  const prompt =
    'これは購入かんばんの「引取実績」という手書きの表の写真です。\n' +
    '表のつくり：左に便（1便〜' + (p.bins || 10) + '便）。各便に品番が数行（印刷された文字）。上に日付 1〜31 の列。' +
    'マスの中に、手書きでかんばんの枚数（整数）が書いてあります。空欄は「書いていない」です。\n' +
    (parts ? '品番の例：' + parts + '\n' : '') +
    (p.marked
      ? '写真の中に、赤い半透明の帯（点線のふち）で1つの列が示してあります。【その帯の列だけ】を読んでください（' + day + '日の列のはずです）。となりの列は読まないこと。\n' +
        '帯の列のいちばん上に印刷された日付の数字を hdr に入れてください。\n'
      : '【' + day + '日】の列だけを読んでください。列は表の上の日付の数字で探し、となりの列とまちがえないこと。\n') +
    '手書きの数字はマスの線をまたいだり、となりのマスにはみ出したりします。どの列のマスかは、数字の書き始めの位置と、上の日付の列の線で決めてください。\n' +
    'すべての便×品番のマスを1つずつ返してください（空欄は n を null）。part は表に印刷された品番をそのまま。\n' +
    '読みにくい・線で消してある・どちらの列か迷う・数字がはっきりしないときは sure を false にし、memo に理由を短く。\n' +
    '写真が引取実績の表でない、または' + day + '日の列が見えないときは cells を空にして note に理由を書いてください。';
  const body = {
    contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: 'image/jpeg', data: p.image } }] }],
    generationConfig: {
      temperature: 0,
      responseMimeType: 'application/json',
      responseSchema: {
        type: 'OBJECT',
        properties: {
          day: { type: 'INTEGER' },
          hdr: { type: 'INTEGER', nullable: true },
          note: { type: 'STRING' },
          cells: { type: 'ARRAY', items: { type: 'OBJECT', properties: {
            bin: { type: 'INTEGER' }, part: { type: 'STRING' }, n: { type: 'INTEGER', nullable: true },
            sure: { type: 'BOOLEAN' }, memo: { type: 'STRING' } }, required: ['bin', 'part', 'sure'] } }
        },
        required: ['cells']
      }
    }
  };
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + SETTING.GEMINI_MODEL + ':generateContent';
  // 2026-12-22b：Google が混んでいる（503）・回数の上限（429）・一時的なエラー（500）のときは、少し待って自動でやり直す（最大4回）
  let r, code, txt;
  for (let i = 0; i < 4; i++) {
    r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': apiKey },
                                 payload: JSON.stringify(body), muteHttpExceptions: true });
    code = r.getResponseCode(); txt = r.getContentText();
    if ([429, 500, 503].indexOf(code) < 0) break;
    if (i < 3) Utilities.sleep([3000, 8000, 15000][i]);
  }
  if (code !== 200) {
    let msg = txt; try { msg = JSON.parse(txt).error.message; } catch (e) {}
    return { ok: false, error: 'Gemini：' + code + ' ' + String(msg).slice(0, 300), photo: photo };
  }
  let res;
  try { res = JSON.parse(JSON.parse(txt).candidates[0].content.parts[0].text); }
  catch (e) { return { ok: false, error: 'Gemini の返事が読めません', photo: photo }; }
  return { ok: true, res: res, photo: photo, model: SETTING.GEMINI_MODEL };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 初回だけ手で実行：ドライブとGmailの許可を出すため */
function testAuth() {
  folder_();
  UrlFetchApp.fetch('https://generativelanguage.googleapis.com/', { muteHttpExceptions: true });   // 2026-12-22：外部（Gemini）への通信の許可
  dataFolder_();
  arrSheet_();
  GmailApp.getAliases();
}
