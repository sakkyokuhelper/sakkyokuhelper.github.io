/**
 * 「はじめての作曲」コメント欄の受け口（Google Apps Script）
 *
 * このコードは Apps Script（script.google.com）に貼り付けて、
 * 「ウェブアプリ」として公開して使います。保存先は下の SPREADSHEET_ID のスプレッドシートです。
 *
 * - サイトから書き込まれたコメントを「コメント」シートに1行ずつ保存します
 * - サイトから一覧を読み込むときは、「状態」が「表示」の行だけを返します
 * - 不適切なコメントは、シートの「状態」を「非表示」に書き換えると消えます
 */

// ▼ 設定：true にすると、新しいコメントは「承認待ち」になり、
//   あなたが「状態」を「表示」に変えるまでサイトに出ません
const REQUIRE_APPROVAL = false;

// 保存先：「はじめての作曲 ご意見（回答）」スプレッドシート
const SPREADSHEET_ID = '1erQYbSwwlC273uYez_Q68zvLLQfpSZVh4tU0cEZWgU0';
const SHEET_NAME = 'コメント';
const MAX_NAME = 20;       // 名前の最大文字数
const MAX_TEXT = 800;      // コメントの最大文字数
const MAX_PER_HOUR = 30;   // 1時間に受け付ける最大件数（荒らし対策）
const LIST_LIMIT = 200;    // サイトに表示する最大件数（新しい順）

// シートがなければ作る（見出し行つき）
function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['日時', '名前', 'コメント', '状態']);
    sh.setFrozenRows(1);
    sh.setColumnWidth(3, 500);
  }
  return sh;
}

// 結果をJSONで返す
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 【読み込み】サイトがコメント一覧を取りに来たとき
function doGet() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return json_({ ok: true, comments: [] });
  const rows = sh.getRange(2, 1, last - 1, 4).getValues();
  const comments = rows
    .filter(r => r[3] === '表示')
    .map(r => ({
      time: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      name: String(r[1]),
      text: String(r[2]),
    }))
    .reverse()
    .slice(0, LIST_LIMIT);
  return json_({ ok: true, comments: comments });
}

// 【書き込み】サイトからコメントが送られてきたとき
function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '形式が正しくありません' }); }

  // 機械による自動投稿対策：人には見えない欄に何か入っていたら無視
  if (data.website) return json_({ ok: true, pending: false });

  const name = String(data.name || '').trim().slice(0, MAX_NAME) || '名無しさん';
  const text = String(data.text || '').trim();
  if (!text) return json_({ ok: false, error: 'コメントが空です' });
  if (text.length > MAX_TEXT) return json_({ ok: false, error: MAX_TEXT + '文字以内で書いてください' });

  // 1時間あたりの件数を数えて、多すぎたら止める
  const cache = CacheService.getScriptCache();
  const key = 'count-' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMddHH');
  const count = Number(cache.get(key) || 0);
  if (count >= MAX_PER_HOUR) return json_({ ok: false, error: '書き込みが混み合っています。しばらくしてからお試しください' });
  cache.put(key, String(count + 1), 3600);

  // スプレッドシートの数式として動かないよう、先頭が = + - @ なら ' をつける
  const safe = s => (/^[=+\-@]/.test(s) ? "'" + s : s);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet_().appendRow([new Date(), safe(name), safe(text), REQUIRE_APPROVAL ? '承認待ち' : '表示']);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, pending: REQUIRE_APPROVAL });
}
