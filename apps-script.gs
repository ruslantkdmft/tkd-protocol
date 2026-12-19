// Paste this into the Google Sheet: Extensions -> Apps Script.
// Then: Deploy -> New deployment -> Web app, "Execute as: Me", "Who has access: Anyone".
const SHEET_NAME = 'Запросы на перенос';
const HEADERS = ['Дата и время', 'Спортсмен', 'Данные', 'Тренер', 'Сейчас в категории', 'Перенести в категорию №'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) {
      sh = ss.insertSheet(SHEET_NAME);
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    const d = JSON.parse(e.postData.contents);
    sh.appendRow([new Date(), d.athlete, d.info, d.coach, d.current, String(d.target)]);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
