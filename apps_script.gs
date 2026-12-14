/**
 * アイス評価実験: データ受信用 Google Apps Script
 * スプレッドシートに紐づけたスクリプトとして貼り付けて使います。
 * ice_swipe.html から送られた JSON(配列)を「data」シートに追記します。
 */
const SHEET_NAME = 'data';

// 列の順番(ice_swipe.html が送るキーと同じ)
const HEADERS = [
  'participant', 'condition',
  'up_means', 'down_means',
  'trial', 'image',
  'swipe_dir', 'swipe_meaning', 'swipe_rt_ms',
  'rating_order', 'rating', 'rating_label', 'rating_rt_ms',
  'timestamp',
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);   // 同時送信が重なっても順番に書き込む
  try {
    const rows = JSON.parse(e.postData.contents);
    if (!Array.isArray(rows) || rows.length === 0) throw new Error('empty');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);

    const values = rows.map(r => HEADERS.map(h => (r[h] === undefined ? '' : r[h])));
    sheet.getRange(sheet.getLastRow() + 1, 1, values.length, HEADERS.length).setValues(values);

    return json({ ok: true, n: values.length });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ブラウザでURLを開いたときの動作確認用
function doGet() {
  return json({ ok: true, message: 'ice experiment endpoint is running' });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
