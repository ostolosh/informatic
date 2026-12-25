/**
 * Приймає результати підсумкових робіт із сайту «Інформатика 5–11»
 * і дописує їх у вкладку «Результати» цієї Google Таблиці.
 * Кожна спроба — окремий рядок; старі рядки ніколи не змінюються,
 * тож результати минулих навчальних років лишаються в таблиці.
 * Для кожного учня є окрема вкладка «Прізвище І.Б.» з усіма його спробами (питання й
 * відповіді); вкладки — у порядку здачі, остання здана робота — крайня права вкладка. Службова прихована вкладка «Відповіді» потрібна для документів. Для кожного
 * учня й роботи створюється Google Документ формату A4 для друку — у папці
 * «Підсумкові роботи — звіти» / навчальний рік / клас (поруч із таблицею).
 * Скасовані учнями роботи записуються на окрему вкладку «Скасовані» (і рядком у вкладку учня):
 * вони не оцінюються й не рахуються як спроби.
 */
var TOKEN = 'XTE_DTKdFIRq';   // той самий код, що й RESULTS.token у index.html
var SHEET = 'Результати';
// таблиця «Підсумкові роботи — результати учнів» (працює, навіть якщо скрипт створено не з таблиці)
var SPREADSHEET_ID = '1XHa5DTVxuqfn9ZaI-NRXyhAvvCmhdaQ44qqQJAIPUwo';
var HEAD = ['Дата', 'Час', 'Навчальний рік', 'Учень', 'Клас', 'Клас за програмою', 'Підручник', 'Робота',
  'Оцінка', 'Бали за відповіді', 'Зниження за перездачу', 'Правильних', 'Усього питань', 'Спроба', 'Тривалість, хв', 'ID',
  'Виходи зі сторінки', 'Поза сторінкою', 'Пастка ШІ'];
var ID_COL = 15;                    // номер колонки ID, рахуючи з 0
var LV_COL = 16, AI_COL = 18;       // виходи зі сторінки й пастка ШІ (колонки Q і S)
// пастка ШІ: від скількох збігів (і частки від усіх питань) рядок підсвічується
var AI_MIN = 3, AI_SHARE = 0.4;
// кожна перездача знижує оцінку ще на STEP; MAX — усього спроб (як RETAKE на сайті)
var STEP = 1, MAX = 5;
var ANSWERS = 'Відповіді';
var CANCELS = 'Скасовані';
var CHEAD = ['Дата', 'Час', 'Навчальний рік', 'Учень', 'Клас', 'Клас за програмою', 'Підручник', 'Робота',
  'Відповідей до скасування', 'Усього питань', 'Тривалість, хв', 'Виходи зі сторінки', 'Поза сторінкою', 'Пастка ШІ', 'ID'];
var AHEAD = ['ID спроби', '№', 'Рівень', 'Питання', 'Відповідь учня', 'Правильна відповідь', 'Результат'];
var REPORTS = 'Підсумкові роботи — звіти';
// які спроби показувати в документі детально: 'best' — лише найкращу, 'all' — усі
var DETAILS = 'best';

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out('bad json'); }
  if (d && d.cancel && d.ctoken === TOKEN) return cancelled(d);   // скасована робота — окремо, без оцінки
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
      n === 1 ? 1 : n > MAX ? n + ' (понад ліміт)' : n + ' (повторна)', Number(d.dur) || '', clean(d.id),
      d.lv == null ? '' : Number(d.lv) || 0, d.lvs == null ? '' : fmtSec(d.lvs), d.ait ? (Number(d.ai) || 0) + ' з ' + Number(d.ait) : ''
    ]);
    var lr = sh.getLastRow();
    if (Number(d.lv) > 0) sh.getRange(lr, LV_COL + 1, 1, 2).setBackground('#fff2cc');
    if (d.ait && Number(d.ai) >= AI_MIN && Number(d.ai) >= AI_SHARE * Number(d.ait)) sh.getRange(lr, AI_COL + 1).setBackground('#f4cccc');
    var arows = [];
    if (d.qa && d.qa.length) {
      var ash = answersSheet();
      arows = d.qa.map(function (x, k) { return [clean(d.id), k + 1, Number(x.lv) || '', clean(x.q, 3000), clean(x.a, 1000), clean(x.r, 1000), x.ok ? 'правильно' : 'неправильно']; });
      ash.getRange(ash.getLastRow() + 1, 1, arows.length, AHEAD.length).setValues(arows);
    }
    // вкладка учня з усіма спробами; помилка тут не заважає запису результату
    try {
      var tab = writeStudentTab(sh.getRange(sh.getLastRow(), 1, 1, HEAD.length).getDisplayValues()[0], arows);
      sh.getRange(sh.getLastRow(), 4).setRichTextValue(SpreadsheetApp.newRichTextValue()
        .setText(clean(d.nm)).setLinkUrl('#gid=' + tab.getSheetId()).build());
    } catch (err) { logError('Вкладка учня ' + d.nm + ': ' + err); }
  } finally { lock.releaseLock(); }
  // документ для друку будуємо поза блокуванням, щоб інші учні не чекали
  try { buildReport(d.nm, d.cl, year, d.work); }
  catch (err) { logError('Звіт для ' + d.nm + ': ' + err); }
  return out('ok');
}

/* ---------- Документи для друку ---------- */
// логотип сайту (PNG у base64) для першого рядка звіту
var LOGO = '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';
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
  // A4 з невеликими полями (1 см згори й знизу), щоб звіт уміщався на один аркуш
  body.setPageWidth(595.3).setPageHeight(841.9).setMarginTop(28).setMarginBottom(28).setMarginLeft(40).setMarginRight(34);

  var head = para(body, '  ' + work, 14, true, DocumentApp.ParagraphHeading.HEADING1);
  try { head.insertInlineImage(0, Utilities.newBlob(Utilities.base64Decode(LOGO), 'image/png', 'logo.png')).setWidth(26).setHeight(26); }
  catch (err) { logError('Логотип у звіті: ' + err); } // звіт важливіший за логотип
  para(body, 'Учень: ' + first.nm + '    Клас: ' + first.cl + '    Навчальний рік: ' + year + '    Підручник: ' + first.prog, 9.5);
  para(body, 'Зараховано: ' + best.grade + ' з 12 (спроба ' + best.n + ', ' + best.date + ')', 10.5, true).setSpacingAfter(4);

  var t = [['Спроба', 'Дата і час', 'Правильних', 'Бали за відповіді', 'Зниження', 'Оцінка']];
  tries.forEach(function (x) { t.push([String(x.n), x.date + ' ' + x.time, x.c + ' з ' + x.t, String(x.raw), x.pen ? '−' + x.pen : '0', String(x.grade)]); });
  var tbl = body.appendTable(t);
  styleTable(tbl);
  tbl.getRow(tries.indexOf(best) + 1).editAsText().setBold(true);

  var answers = answersSheet(), al = answers.getLastRow();
  var all = al > 1 ? answers.getRange(2, 1, al - 1, AHEAD.length).getDisplayValues() : [];
  (DETAILS === 'all' ? tries : [best]).forEach(function (x) {
    para(body, 'Спроба ' + x.n + ' — ' + x.date + ', ' + x.time + '. Оцінка ' + x.grade + ' з 12, правильних ' + x.c + ' з ' + x.t,
      11, true, DocumentApp.ParagraphHeading.HEADING2).setSpacingBefore(8).setSpacingAfter(4);
    var rows = all.filter(function (r) { return String(r[0]) === x.id; });
    if (!rows.length) { para(body, 'Відповіді цієї спроби не збережено.', 9.5); return; }
    var at = [['№', 'Питання', 'Відповідь учня', 'Правильна відповідь', '']];
    rows.forEach(function (r) { at.push([String(r[1]), String(r[3]) + ' (рівень ' + r[2] + ')', String(r[4]) || '—', String(r[5]), r[6] === 'правильно' ? '✓' : '✗']); });
    var a = body.appendTable(at);
    styleTable(a);
    [22, 265, 110, 102, 22].forEach(function (w, k) { a.setColumnWidth(k, w); });
    rows.forEach(function (r, k) { a.getRow(k + 1).getCell(4).editAsText().setForegroundColor(r[6] !== 'правильно' ? '#c62828' : '#2e7d32'); });
  });
  para(body, 'Учитель: ____________________        Дата: ____________', 10).setSpacingBefore(14);
  // перший порожній абзац, який лишає clear(), прибираємо
  if (body.getNumChildren() > 1 && body.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH && body.getChild(0).asParagraph().getText() === '') body.getChild(0).removeFromParent();
  // абзаци, які Документи додають після таблиць, — мінімальні, щоб не було зайвих відступів
  for (var i = 0; i < body.getNumChildren(); i++) {
    var el = body.getChild(i);
    if (el.getType() === DocumentApp.ElementType.PARAGRAPH && el.asParagraph().getText() === '')
      try { el.asParagraph().setSpacingBefore(0).setSpacingAfter(0).setLineSpacing(1).editAsText().setFontSize(2); } catch (err) { /* не критично */ }
  }
  doc.saveAndClose();
}
// абзац звіту без стандартних великих відступів Google Документів
function para(body, text, size, bold, heading) {
  var p = body.appendParagraph(text);
  if (heading) p.setHeading(heading);
  p.setSpacingBefore(0).setSpacingAfter(2).setLineSpacing(1.05);
  p.editAsText().setFontSize(size).setBold(!!bold).setForegroundColor('#000000');
  return p;
}
// компактна таблиця: дрібніший шрифт, малі внутрішні відступи клітинок
function styleTable(tbl) {
  tbl.setBorderColor('#9e9e9e');
  tbl.editAsText().setFontSize(8.5);
  for (var r = 0; r < tbl.getNumRows(); r++) {
    var row = tbl.getRow(r);
    for (var c = 0; c < row.getNumCells(); c++) {
      var cell = row.getCell(c).setPaddingTop(1.5).setPaddingBottom(1.5).setPaddingLeft(3).setPaddingRight(3);
      for (var k = 0; k < cell.getNumChildren(); k++) {
        if (cell.getChild(k).getType() === DocumentApp.ElementType.PARAGRAPH)
          cell.getChild(k).asParagraph().setSpacingBefore(0).setSpacingAfter(0).setLineSpacing(1);
      }
      if (r === 0) cell.setBackgroundColor('#e8eef7');
    }
  }
  tbl.getRow(0).editAsText().setBold(true);
}
function reportFolder(year, cl) {
  var parents = DriveApp.getFileById(SPREADSHEET_ID).getParents();
  var base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  var root = sub(base, REPORTS), y = sub(root, String(year).replace('/', '–'));
  return sub(y, String(cl || 'Без класу').toUpperCase().replace(/[\s\-–—]+/g, '') || 'Без класу');
}
function sub(parent, name) { var it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
/* ---------- Вкладка учня: «Прізвище І.Б.», усі спроби підряд ---------- */
var SERVICE = [SHEET, ANSWERS, CANCELS, 'Помилки'];
var SHEAD = ['№', 'Рівень', 'Питання', 'Відповідь учня', 'Правильна відповідь', 'Результат'];
// «Остолош Владислав Васильович» → «Остолош В.В.»
function shortName(nm) {
  var w = String(nm || '').replace(/[\[\]*?\/\\:]/g, '').trim().split(/\s+/).filter(String);
  if (!w.length) return 'Без імені';
  var s = w[0].charAt(0).toUpperCase() + w[0].slice(1);
  if (w.length > 1) s += ' ' + w.slice(1, 3).map(function (x) { return x.charAt(0).toUpperCase() + '.'; }).join('');
  return s.slice(0, 90);
}
// шукає вкладку цього учня (повне ім'я записане в A1); якщо ініціали збігаються в різних учнів — додає клас
function studentSheet(nm, cl) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), base = shortName(nm), key = norm(nm), name = base;
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) {
    var t = all[i].getName();
    if (SERVICE.indexOf(t) < 0 && (t === base || t.indexOf(base + ' (') === 0) && norm(all[i].getRange('A1').getValue()) === key) return all[i];
  }
  for (var k = 2; ss.getSheetByName(name); k++) name = base + ' (' + (k === 2 ? String(cl || k).toUpperCase() : k) + ')';
  var sh = ss.insertSheet(name, ss.getSheets().length);   // нова вкладка — в кінці
  sh.getRange('A1').setValue(clean(nm)).setFontSize(14).setFontWeight('bold');
  sh.getRange('A2').setValue('Усі спроби підсумкових робіт: екзамен і перездачі (найновіша — внизу)').setFontColor('#666666');
  sh.setColumnWidth(1, 40); sh.setColumnWidth(2, 60); sh.setColumnWidth(3, 420);
  sh.setColumnWidth(4, 220); sh.setColumnWidth(5, 220); sh.setColumnWidth(6, 110);
  sh.setFrozenRows(2);
  return sh;
}
// r — рядок із «Результати» (як видно в таблиці), qa — рядки з «Відповіді» цієї спроби
function writeStudentTab(r, qa) {
  var sh = studentSheet(r[3], r[4]), id = String(r[ID_COL]);
  if (sh.createTextFinder(id).matchEntireCell(true).findNext()) return sh;   // ця спроба вже є
  // вкладки йдуть у порядку здачі: учень, що щойно здавав (чи перездавав), — остання вкладка
  var ss = sh.getParent();
  if (sh.getIndex() < ss.getSheets().length) { ss.setActiveSheet(sh); ss.moveActiveSheet(ss.getSheets().length); }
  var row = sh.getLastRow() + 2;
  var title = r[7] + ' · Спроба ' + r[13] + ' · ' + r[0] + ' ' + r[1] + ' · клас ' + r[4] + ' · ' + r[2];
  sh.getRange(row, 1, 1, 5).merge().setValue(title).setFontWeight('bold').setBackground('#d9e2f3');
  sh.getRange(row, 6).setValue(id).setFontColor('#999999').setFontSize(8).setBackground('#d9e2f3');
  sh.getRange(row + 1, 1, 1, 5).merge().setValue('Оцінка: ' + r[8] + ' з 12 · бали за відповіді ' + r[9] +
    (Number(r[10]) ? ' − ' + r[10] + ' за перездачу' : '') + ' · правильних ' + r[11] + ' з ' + r[12] + (r[14] ? ' · ' + r[14] + ' хв' : ''))
    .setFontWeight('bold');
  if (r[LV_COL] !== '' || r[AI_COL]) sh.getRange(row, 7).setValue('Виходи зі сторінки: ' + (r[LV_COL] || 0) + (Number(r[LV_COL]) ? ' (' + r[LV_COL + 1] + ')' : '') +
    (r[AI_COL] ? ' · пастка ШІ: ' + r[AI_COL] : '')).setFontColor('#7f6000');
  if (!qa.length) { sh.getRange(row + 2, 1, 1, 5).merge().setValue('Відповіді цієї спроби не надсилалися (стара версія сайту).').setFontColor('#999999'); return sh; }
  sh.getRange(row + 2, 1, 1, SHEAD.length).setValues([SHEAD]).setFontWeight('bold').setBackground('#eeeeee');
  var body = qa.map(function (x) { return [x[1], x[2], clean(x[3], 3000), clean(x[4], 1000), clean(x[5], 1000), x[6] === 'правильно' ? '✓ правильно' : '✗ неправильно']; });
  var rg = sh.getRange(row + 3, 1, body.length, SHEAD.length);
  rg.setValues(body).setWrap(true).setVerticalAlignment('top');
  body.forEach(function (x, k) { sh.getRange(row + 3 + k, 6).setFontColor(x[5].charAt(0) === '✓' ? '#1e7b34' : '#b3261e'); });
  sh.getRange(row + 2, 1, body.length + 1, SHEAD.length).setBorder(true, true, true, true, true, true, '#bbbbbb', SpreadsheetApp.BorderStyle.SOLID);
  return sh;
}
// створює вкладки учнів для вже записаних спроб (запустити один раз у редакторі)
function rebuildStudentTabs() {
  var sh = sheet(), last = sh.getLastRow();
  if (last < 2) return;
  var ash = answersSheet(), al = ash.getLastRow();
  var ans = al > 1 ? ash.getRange(2, 1, al - 1, AHEAD.length).getDisplayValues() : [];
  var rows = sh.getRange(2, 1, last - 1, HEAD.length).getDisplayValues();
  rows.forEach(function (r, i) {
    var tab = writeStudentTab(r, ans.filter(function (a) { return a[0] === r[ID_COL]; }));
    sh.getRange(i + 2, 4).setRichTextValue(SpreadsheetApp.newRichTextValue().setText(r[3]).setLinkUrl('#gid=' + tab.getSheetId()).build());
  });
  Logger.log('Готово: вкладки учнів створено.');
}

/* ---------- Скасовані роботи: окрема вкладка, без оцінки й без зарахування спроби ---------- */
function cancelled(d) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sh = ss.getSheetByName(CANCELS) || ss.insertSheet(CANCELS);
    if (sh.getLastRow() === 0) { sh.appendRow(CHEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, CHEAD.length).setFontWeight('bold'); }
    var last = sh.getLastRow(), id = clean(d.id);
    if (last > 1 && sh.getRange(2, CHEAD.length, last - 1, 1).getValues().some(function (r) { return String(r[0]) === id; })) return out('duplicate');
    var when = new Date(d.iso || Date.now()), year = schoolYear(when);
    var ans = Number(d.ans) || 0, hit = Number(d.ai) || 0, lv = Number(d.lv) || 0;
    sh.appendRow([
      Utilities.formatDate(when, 'Europe/Kyiv', 'dd.MM.yyyy'),
      Utilities.formatDate(when, 'Europe/Kyiv', 'HH:mm'),
      year, clean(d.nm), clean(d.cl), Number(d.g) || '', clean(d.prog), clean(d.work),
      ans, Number(d.t) || 0, Number(d.dur) || '', lv, fmtSec(d.lvs), d.ait ? hit + ' з ' + ans : '', id
    ]);
    var lr = sh.getLastRow();
    if (lv > 0) sh.getRange(lr, 12, 1, 2).setBackground('#fff2cc');
    if (ans && hit >= AI_MIN && hit >= AI_SHARE * ans) sh.getRange(lr, 14).setBackground('#f4cccc');
    try {   // ім'я учня — посилання на його вкладку
      var tab = noteCancelInStudentTab(d, year, ans, hit, lv);
      sh.getRange(lr, 4).setRichTextValue(SpreadsheetApp.newRichTextValue().setText(clean(d.nm)).setLinkUrl('#gid=' + tab.getSheetId()).build());
    } catch (err) { logError('Скасування ' + d.nm + ': ' + err); }
  } finally { lock.releaseLock(); }
  return out('ok');
}
// рядок про скасовану роботу у вкладці учня, щоб уся історія учня була в одному місці
function noteCancelInStudentTab(d, year, ans, hit, lv) {
  var sh = studentSheet(d.nm, d.cl), id = clean(d.id);
  if (sh.createTextFinder(id).matchEntireCell(true).findNext()) return sh;   // уже записано
  var when = new Date(d.iso || Date.now());
  var text = clean(d.work) + ' · Скасована робота · ' + Utilities.formatDate(when, 'Europe/Kyiv', 'dd.MM.yyyy HH:mm') +
    ' · клас ' + clean(d.cl) + ' · ' + year + ' · відповідей ' + ans + ' з ' + (Number(d.t) || 0) +
    ' · виходів зі сторінки: ' + lv + (lv ? ' (' + fmtSec(d.lvs) + ')' : '') + (d.ait ? ' · пастка ШІ: ' + hit + ' з ' + ans : '') + ' · не оцінюється';
  var row = sh.getLastRow() + 2;
  sh.getRange(row, 1, 1, 5).merge().setValue(text).setFontWeight('bold').setBackground('#fce5cd').setWrap(true);
  sh.getRange(row, 6).setValue(id).setFontColor('#999999').setFontSize(8).setBackground('#fce5cd');
  return sh;
}

function answersSheet() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(ANSWERS) || ss.insertSheet(ANSWERS);
  if (!sh.isSheetHidden()) sh.hideSheet();   // службова: дані для документів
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
  // таблиця зі старої версії: дописуємо нові заголовки праворуч
  else if (sh.getRange(1, HEAD.length).getValue() === '') sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  return sh;
}
// секунди → «1 хв 40 с»
function fmtSec(sec) {
  sec = Math.round(Number(sec) || 0);
  var m = Math.floor(sec / 60), x = sec % 60;
  return m ? m + ' хв' + (x ? ' ' + x + ' с' : '') : x + ' с';
}
function norm(s) { return String(s || '').toLowerCase().replace(/[\s'’ʼ`.\-–—]+/g, ''); }
// текст, а не формула: захист від рядків, що починаються з = + - @
function clean(s, max) { s = String(s == null ? '' : s).slice(0, max || 200); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function out(s) { return ContentService.createTextOutput(s); }
