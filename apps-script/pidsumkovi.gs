/**
 * Приймає результати підсумкових робіт із сайту «Інформатика 5–11»
 * і дописує їх у вкладку «Результати» цієї Google Таблиці.
 * Кожна спроба — окремий рядок; старі рядки ніколи не змінюються,
 * тож результати минулих навчальних років лишаються в таблиці.
 * Питання й відповіді кожної спроби пишуться у вкладку «Відповіді», а для кожного
 * учня й роботи створюється Google Документ формату A4 для друку — у папці
 * «Підсумкові роботи — звіти» / навчальний рік / клас (поруч із таблицею).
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
var ANSWERS = 'Відповіді';
var AHEAD = ['ID спроби', '№', 'Рівень', 'Питання', 'Відповідь учня', 'Правильна відповідь', 'Результат'];
var REPORTS = 'Підсумкові роботи — звіти';
// які спроби показувати в документі детально: 'best' — лише найкращу, 'all' — усі
var DETAILS = 'best';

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
    if (d.qa && d.qa.length) {
      var ash = answersSheet();
      var arows = d.qa.map(function (x, k) { return [clean(d.id), k + 1, Number(x.lv) || '', clean(x.q, 3000), clean(x.a, 1000), clean(x.r, 1000), x.ok ? 'правильно' : 'неправильно']; });
      ash.getRange(ash.getLastRow() + 1, 1, arows.length, AHEAD.length).setValues(arows);
    }
  } finally { lock.releaseLock(); }
  // документ для друку будуємо поза блокуванням, щоб інші учні не чекали
  try { buildReport(d.nm, d.cl, year, d.work); }
  catch (err) { logError('Звіт для ' + d.nm + ': ' + err); }
  return out('ok');
}

/* ---------- Документи для друку ---------- */
function buildReport(nm, cl, year, work) {
  var who = norm(nm) + '|' + norm(cl), sh = sheet(), last = sh.getLastRow();
  if (last < 2) return;
  // getDisplayValues: дату й час беремо так, як їх видно в таблиці
  var tries = sh.getRange(2, 1, last - 1, HEAD.length).getDisplayValues().filter(function (r) {
    return r[2] === year && r[7] === work && norm(r[3]) + '|' + norm(r[4]) === who;
  }).map(function (r, i) {
    return { n: i + 1, date: r[0], time: r[1], grade: Number(r[8]), raw: Number(r[9]), pen: Number(r[10]), c: r[11], t: r[12], dur: r[14], id: String(r[ID_COL]), nm: r[3], cl: r[4], prog: r[6], g: r[5] };
  });
  if (!tries.length) return;
  var best = tries.reduce(function (b, x) { return x.grade > b.grade ? x : b; }, tries[0]);
  var first = tries[0];

  var title = first.nm + ' — ' + work + ' (' + year + ')';
  var folder = reportFolder(year, first.cl);
  var it = folder.getFilesByName(title), doc;
  if (it.hasNext()) { doc = DocumentApp.openById(it.next().getId()); doc.getBody().clear(); }
  else { doc = DocumentApp.create(title); DriveApp.getFileById(doc.getId()).moveTo(folder); }
  var body = doc.getBody();
  body.setPageWidth(595.3).setPageHeight(841.9).setMarginTop(50).setMarginBottom(50).setMarginLeft(56).setMarginRight(42);

  body.appendParagraph(work).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('Учень: ' + first.nm + '    Клас: ' + first.cl + '    Навчальний рік: ' + year + '    Підручник: ' + first.prog);
  body.appendParagraph('Зараховано: ' + best.grade + ' з 12 (спроба ' + best.n + ', ' + best.date + ')').editAsText().setBold(true);

  var t = [['Спроба', 'Дата і час', 'Правильних', 'Бали за відповіді', 'Зниження', 'Оцінка']];
  tries.forEach(function (x) { t.push([String(x.n), x.date + ' ' + x.time, x.c + ' з ' + x.t, String(x.raw), x.pen ? '−' + x.pen : '0', String(x.grade)]); });
  var tbl = body.appendTable(t);
  styleTable(tbl);
  tbl.getRow(tries.indexOf(best) + 1).editAsText().setBold(true);

  var answers = answersSheet(), al = answers.getLastRow();
  var all = al > 1 ? answers.getRange(2, 1, al - 1, AHEAD.length).getDisplayValues() : [];
  (DETAILS === 'all' ? tries : [best]).forEach(function (x) {
    body.appendParagraph('Спроба ' + x.n + ' — ' + x.date + ', ' + x.time + '. Оцінка ' + x.grade + ' з 12, правильних ' + x.c + ' з ' + x.t)
      .setHeading(DocumentApp.ParagraphHeading.HEADING2);
    var rows = all.filter(function (r) { return String(r[0]) === x.id; });
    if (!rows.length) { body.appendParagraph('Відповіді цієї спроби не збережено.'); return; }
    var at = [['№', 'Питання', 'Відповідь учня', 'Правильна відповідь', '']];
    rows.forEach(function (r) { at.push([String(r[1]), String(r[3]) + '\n(рівень ' + r[2] + ')', String(r[4]) || '—', String(r[5]), r[6] === 'правильно' ? '✓' : '✗']); });
    var a = body.appendTable(at);
    styleTable(a);
    [28, 200, 110, 110, 22].forEach(function (w, k) { a.setColumnWidth(k, w); });
    rows.forEach(function (r, k) { if (r[6] !== 'правильно') a.getRow(k + 1).getCell(4).editAsText().setForegroundColor('#c62828'); else a.getRow(k + 1).getCell(4).editAsText().setForegroundColor('#2e7d32'); });
  });
  body.appendParagraph('');
  body.appendParagraph('Учитель: ____________________        Дата: ____________');
  // перший порожній абзац, який лишає clear(), прибираємо
  if (body.getNumChildren() > 1 && body.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH && body.getChild(0).asParagraph().getText() === '') body.getChild(0).removeFromParent();
  doc.saveAndClose();
}
function styleTable(tbl) {
  tbl.setBorderColor('#9e9e9e');
  tbl.editAsText().setFontSize(9);
  var h = tbl.getRow(0); h.editAsText().setBold(true);
  for (var i = 0; i < h.getNumCells(); i++) h.getCell(i).setBackgroundColor('#e8eef7');
}
function reportFolder(year, cl) {
  var parents = DriveApp.getFileById(SPREADSHEET_ID).getParents();
  var base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  var root = sub(base, REPORTS), y = sub(root, String(year).replace('/', '–'));
  return sub(y, String(cl || 'Без класу').toUpperCase().replace(/[\s\-–—]+/g, '') || 'Без класу');
}
function sub(parent, name) { var it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function answersSheet() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(ANSWERS) || ss.insertSheet(ANSWERS);
  if (sh.getLastRow() === 0) { sh.appendRow(AHEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, AHEAD.length).setFontWeight('bold'); }
  return sh;
}
function logError(msg) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName('Помилки') || ss.insertSheet('Помилки');
  sh.appendRow([new Date(), String(msg).slice(0, 500)]);
}

// Меню в таблиці: «Звіти» → «Перебудувати всі звіти» (якщо змінили DETAILS чи щось видалили)
// Запустіть один раз у редакторі (▶ Виконати), щоб Google попросив дозвіл на Диск і Документи.
// Без try/catch: якщо дозволу немає, помилку буде видно в журналі виконання.
function nadatyDozvoly() {
  if (ScriptApp.requireAllScopes) ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  var d = DocumentApp.create('перевірка дозволу');
  DriveApp.getFileById(d.getId()).setTrashed(true);
  Logger.log('Дозволи є: Диск і Документи працюють.');
}

function onOpen() {
  try { SpreadsheetApp.getUi().createMenu('Звіти').addItem('Перебудувати всі звіти', 'rebuildAllReports').addToUi(); } catch (e) { /* скрипт не прив'язаний до таблиці */ }
}
function rebuildAllReports() {
  var sh = sheet(), last = sh.getLastRow(), done = {};
  if (last < 2) return;
  sh.getRange(2, 1, last - 1, HEAD.length).getDisplayValues().forEach(function (r) {
    var k = r[2] + '|' + r[7] + '|' + norm(r[3]) + '|' + norm(r[4]);
    if (done[k]) return; done[k] = 1;
    try { buildReport(r[3], r[4], r[2], r[7]); } catch (err) { logError('Звіт для ' + r[3] + ': ' + err); }
  });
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
function clean(s, max) { s = String(s == null ? '' : s).slice(0, max || 200); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function out(s) { return ContentService.createTextOutput(s); }
