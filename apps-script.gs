// Standalone Apps Script project (script.google.com) writing to the protocol sheet.
// Then: Deploy -> New deployment -> Web app, "Execute as: Me", "Who has access: Anyone".
const SHEET_NAME = 'Запросы на перенос';
const HEADERS = ['Дата и время', 'Спортсмен', 'Данные', 'Тренер', 'Сейчас в категории', 'Перенести в категорию №'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById('1GUWCrcUkhqjhZouQV1qA3R1QQbmbiqr9qh6d64W_uYk');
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
