/**
 * Приём ответов гостей с онлайн-приглашения в Google Таблицу.
 * Вставьте этот код в Расширения → Apps Script и опубликуйте как веб-приложение.
 */
const SHEET_NAME = 'Ответы гостей';
const ANSWERS = { '1': ['Придёт', 1], '2': ['Придут вдвоём', 2], '0': ['Не сможет', 0] };

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const p = (e && e.parameter) || {};
    const a = ANSWERS[p.guests] || ['', ''];
    sh.appendRow([new Date(), clean_(p.name), a[0], a[1], p.lang === 'kz' ? 'Қазақша' : 'Русский']);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// Запустите один раз вручную (кнопка «Выполнить»), чтобы создать шапку таблицы.
function setup() {
  getSheet_();
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    ss.setSpreadsheetTimeZone('Asia/Almaty');
    sh.appendRow(['Когда ответил', 'Имя', 'Ответ', 'Сколько человек', 'Язык']);
    sh.getRange('G1').setValue('Всего придут:');
    sh.getRange('H1').setFormula('=SUM(D2:D)');
    sh.getRange('A1:H1').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 220); sh.setColumnWidth(3, 140);
    sh.getRange('A:A').setNumberFormat('dd.MM.yyyy HH:mm');
  }
  return sh;
}

// Обрезает длинный текст и не даёт вставить формулу в таблицу.
function clean_(v) {
  v = String(v || '').trim().slice(0, 100);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
