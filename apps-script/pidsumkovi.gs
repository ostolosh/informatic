/**
 * Приймає результати підсумкових робіт із сайту «Інформатика 5–11»
 * і дописує їх у вкладку «Результати» цієї Google Таблиці.
 * Кожна спроба — окремий рядок; старі рядки ніколи не змінюються,
 * тож результати минулих навчальних років лишаються в таблиці.
 */
var TOKEN = 'XTE_DTKdFIRq';   // той самий код, що й RESULTS.token у index.html
var SHEET = 'Результати';
// таблиця «Підсумкові роботи — результати учнів» (працює, навіть якщо скрипт створено не з таблиці)
var SPREADSHEET_ID = '1XHa5DTVxuqfn9ZaI-NRXyhAvvCmhdaQ44qqQJAIPUwo';
var HEAD = ['Дата', 'Час', 'Навчальний рік', 'Учень', 'Клас', 'Клас за програмою', 'Підручник', 'Робота',
  'Оцінка', 'Бали за відповіді', 'Зниження за перездачу', 'Правильних', 'Усього питань', 'Спроба', 'Тривалість, хв', 'ID'];
var ID_COL = 15;                    // номер колонки ID, рахуючи з 0
// кожна перездача знижує оцінку ще на STEP; MAX — усього спроб (як RETAKE на сайті)
var STEP = 1, MAX = 5;

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out('bad json'); }
  if (!d || d.token !== TOKEN) return out('bad token');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet();
    var last = sh.getLastRow();
    var rows = last > 1 ? sh.getRange(2, 1, last - 1, HEAD.length).getValues() : [];
    var when = new Date(d.iso || Date.now());
    var year = schoolYear(when);
    var who = norm(d.nm) + '|' + norm(d.cl);
    var n = 1;
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][ID_COL]) === String(d.id)) return out('duplicate');          // уже записано
      if (rows[i][2] === year && rows[i][7] === d.work && norm(rows[i][3]) + '|' + norm(rows[i][4]) === who) n++;
    }
    // спроби рахуються по всій таблиці, з усіх комп'ютерів, у межах навчального року
    var raw = Number(d.raw != null ? d.raw : d.p) || 0;
    var pen = n <= 1 ? 0 : STEP * (n - 1);
    var grade = Math.max(Math.min(raw, 1), raw - pen);
    sh.appendRow([
      Utilities.formatDate(when, 'Europe/Kyiv', 'dd.MM.yyyy'),
      Utilities.formatDate(when, 'Europe/Kyiv', 'HH:mm'),
      year, clean(d.nm), clean(d.cl), Number(d.g) || '', clean(d.prog), clean(d.work),
      grade, raw, raw - grade, Number(d.c) || 0, Number(d.t) || 0,
      n === 1 ? 1 : n > MAX ? n + ' (понад ліміт)' : n + ' (повторна)', Number(d.dur) || '', clean(d.id)
    ]);
    return out('ok');
  } finally { lock.releaseLock(); }
}

function doGet() {
  try { return out('Сервіс підсумкових робіт працює. Таблиця: ' + sheet().getParent().getName()); }
  catch (err) { return out('Помилка: ' + err); }
}

// навчальний рік: з 1 вересня до 31 серпня
function schoolYear(dt) {
  var y = Number(Utilities.formatDate(dt, 'Europe/Kyiv', 'yyyy'));
  var m = Number(Utilities.formatDate(dt, 'Europe/Kyiv', 'M'));
  return m >= 9 ? y + '/' + (y + 1) : (y - 1) + '/' + y;
}
function sheet() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) { sh.appendRow(HEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold'); }
  return sh;
}
function norm(s) { return String(s || '').toLowerCase().replace(/[\s'’ʼ`.\-–—]+/g, ''); }
// текст, а не формула: захист від рядків, що починаються з = + - @
function clean(s) { s = String(s == null ? '' : s).slice(0, 200); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function out(s) { return ContentService.createTextOutput(s); }
