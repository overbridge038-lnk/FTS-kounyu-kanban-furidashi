/**
 * 購入かんばん 便別集計 — 受け取り用 GAS（ver 2026-12-16h）
 *
 * できること
 *   ① タブレットから届いた Excel を Googleドライブに保存して、Gmail で送る（前の版と同じ）
 *   ② 日ごとのデータ（振出し・入荷確認）をドライブに保存する（action: 'save'）
 *   ③ 日ごとのデータを返す（action: 'get'）… 事務所のPC（閲覧専用）・別のタブレット用
 *   ④ カレンダー用に、日ごとの枚数などの一覧を返す（action: 'list'）
 *
 * データの置き場所：マイドライブ／購入かんばん便別集計／データ／2026-12-16.json（1日1ファイル）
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
};
const VER = '2026-12-16h';

function doGet(e) {
  // 接続テスト用
  return json_({ ok: true, ver: VER });
}

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.key !== SETTING.KEY) return json_({ ok: false, error: '合言葉がちがいます' });
    if (p.action === 'save') return json_(saveDay_(p));
    if (p.action === 'get')  return json_(getDay_(p.date));
    if (p.action === 'list') return json_(listDays_());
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
      return { ok: true, del: true };
    }
    const day = p.day;
    day.savedAt = new Date().toISOString();
    const text = JSON.stringify(day);
    if (files.hasNext()) {
      files.next().setContent(text);
      while (files.hasNext()) files.next().setTrashed(true);   // 同じ名前が2つあれば1つにする
    } else {
      folder.createFile(name, text, MimeType.PLAIN_TEXT);
    }
    // カレンダー用の一覧（枚数・未送信・入荷の入力・差）。大きすぎるときは差を外す
    let sum = JSON.stringify(day.sum || {});
    if (sum.length > 8000) { const s = Object.assign({}, day.sum); delete s.df; sum = JSON.stringify(s); }
    props.setProperty('d:' + date, sum);
    return { ok: true, at: day.savedAt };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- ③ 日ごとのデータを返す ---------- */
function getDay_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) return { ok: false, error: '日付がちがいます' };
  const files = dataFolder_().getFilesByName(date + '.json');
  if (!files.hasNext()) return { ok: true, day: null };
  return { ok: true, day: JSON.parse(files.next().getBlob().getDataAsString('UTF-8')) };
}

/* ---------- ④ カレンダー用の一覧 ---------- */
function listDays_() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const idx = {};
  Object.keys(all).forEach(k => {
    if (k.indexOf('d:') === 0) { try { idx[k.slice(2)] = JSON.parse(all[k]); } catch (e) {} }
  });
  return { ok: true, idx: idx };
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

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 初回だけ手で実行：ドライブとGmailの許可を出すため */
function testAuth() {
  folder_();
  dataFolder_();
  GmailApp.getAliases();
}
