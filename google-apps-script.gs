/**
 * Збирає заявки з квізу «Колесо бонусів» у Google Таблицю.
 * Вставте цей код у Розширення → Apps Script вашої таблиці і розгорніть як веб-застосунок.
 */
const SHEET_NAME = 'Заявки';
const HEADERS = ['ID', 'Дата заявки', "Ім'я", 'Телефон', 'Email', 'Місто',
                 'Сума', 'Промокод', 'Дійсний до', 'Час виграшу', 'Повторний телефон', 'Джерело'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
    const rowIdx = data.findIndex(r => r[0] === d.id);           // 0-based серед даних
    const phone9 = String(d.phone || '').replace(/\D/g, '').slice(-9);
    const repeat = data.some(r => r[0] !== d.id && String(r[3]).replace(/\D/g, '').slice(-9) === phone9 && phone9);

    if (rowIdx < 0) {
      sh.appendRow([
        d.id, new Date(), d.name || '', "'" + (d.phone || ''), d.email || '', d.city || '',
        d.amount || '', d.code || '', d.until ? new Date(d.until) : '',
        d.stage === 'prize' ? new Date() : '', repeat ? 'ТАК' : '', d.source || ''
      ]);
    } else if (d.stage === 'prize') {
      sh.getRange(rowIdx + 2, 7, 1, 4).setValues([[d.amount, d.code, new Date(d.until), new Date()]]);
    }
    return ContentService.createTextOutput('ok');
  } catch (err) {
    return ContentService.createTextOutput('error: ' + err);
  } finally {
    lock.releaseLock();
  }
}

// Відкрийте URL веб-застосунку в браузері — має з'явитися «працює».
function doGet() {
  return ContentService.createTextOutput('працює');
}
