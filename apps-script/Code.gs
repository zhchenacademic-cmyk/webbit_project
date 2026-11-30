/**
 * 選車紀錄：接收網頁送來的車款編號，寫入試算表
 *
 * 欄位：A 日期時間｜B 車款編號
 * 車款編號：1 牛車、2 摩托車、3 Safari 越野車、4 Tesla 特斯拉
 *
 * 呼叫方式（部署成「網頁應用程式」後）：
 *   POST  網址，表單參數 car=1~4   （網頁用這個）
 *   GET   網址?car=1~4             （可直接在瀏覽器測試）
 */

const SHEET_NAME = '選車記錄';
const HEADERS = ['日期時間', '車款編號'];
const VALID_CARS = [1, 2, 3, 4];

function doPost(e) {
  return saveChoice_(e);
}

function doGet(e) {
  return saveChoice_(e);
}

function saveChoice_(e) {
  const car = Number(e && e.parameter && e.parameter.car);
  if (!VALID_CARS.includes(car)) {
    return reply_({ ok: false, error: '車款編號必須是 1 到 4' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // 多人同時按下時排隊寫入，避免互相覆蓋
  try {
    const sheet = getSheet_();
    const now = new Date();
    sheet.appendRow([now, car]);
    sheet.getRange(sheet.getLastRow(), 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    return reply_({ ok: true, time: now.toISOString(), car: car });
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function reply_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 在編輯器裡直接執行這個函式，可以測試寫入一筆（車款 1） */
function testSave() {
  Logger.log(saveChoice_({ parameter: { car: '1' } }).getContent());
}
