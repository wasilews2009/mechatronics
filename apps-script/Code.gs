/**
 * Арена мехатроніки — живе табло через Google-таблицю.
 * Сторінка екзамену надсилає сюди стан студента (doPost),
 * табло викладача зчитує всі рядки (doGet) кожні 5 секунд.
 */

// Ключ читання табло. ОБОВ'ЯЗКОВО змініть на власний: його вводить лише викладач.
const READ_KEY = 'змініть-цей-ключ';

// Залиште порожнім, якщо скрипт відкрито з таблиці (Розширення → Apps Script).
// Якщо проєкт створено окремо на script.google.com — вставте ID таблиці
// (частина адреси між /d/ і /edit).
const SHEET_ID = '';

const SHEET_NAME = 'Табло';
const HEAD = ['id', 'sur', 'nm', 'gr', 'v', 'st', 'n', 'ok', 'sc', 'str', 'best', 'pr', 'tabs', 'rem', 't', 'ts'];
const ALLOWED_ST = ['arena', 'mission', 'done', 'time'];

// Знаходить таблицю: за SHEET_ID, або ту, з якої відкрито скрипт,
// або (для окремого проєкту без SHEET_ID) створює нову «Арена — табло» і запам'ятовує її.
function book_() {
  if (SHEET_ID) return SpreadsheetApp.openById(SHEET_ID.trim());
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('AUTO_SHEET_ID');
  if (saved) {
    try { return SpreadsheetApp.openById(saved); } catch (err) { /* таблицю видалили — створимо нову */ }
  }
  const created = SpreadsheetApp.create('Арена — табло');
  props.setProperty('AUTO_SHEET_ID', created.getId());
  return created;
}

function sheet_() {
  const ss = book_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['id сесії', 'Прізвище', "Ім'я", 'Група', 'Білет', 'Стан', 'Відповідей', 'Правильних', 'Бали', 'Серія', 'Макс. серія', 'Місія', 'Вкладки', 'Залишок, с', 'Час клієнта', 'Час сервера']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Текст: обрізати й не дати таблиці сприйняти його як формулу.
function text_(v, max) {
  let s = String(v == null ? '' : v).slice(0, max).replace(/[\u0000-\u001f]/g, ' ');
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v, lo, hi) {
  const n = Number(v);
  return isFinite(n) ? Math.max(lo, Math.min(hi, n)) : 0;
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'json' }); }

  if (d.action === 'clear') {
    if (d.key !== READ_KEY) return out_({ ok: false, error: 'key' });
    const sh = sheet_();
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    return out_({ ok: true });
  }

  if (!d.id || !d.sur) return out_({ ok: false, error: 'fields' });
  const row = [
    text_(d.id, 40), text_(d.sur, 60), text_(d.nm, 60), text_(d.gr, 30),
    num_(d.v, 0, 50), ALLOWED_ST.indexOf(d.st) >= 0 ? d.st : 'arena',
    num_(d.n, 0, 30), num_(d.ok, 0, 30), num_(d.sc, 0, 40), num_(d.str, 0, 30), num_(d.best, 0, 30),
    d.pr ? 1 : 0, num_(d.tabs, 0, 999), num_(d.rem, 0, 7200), num_(d.t, 0, 9e15), Date.now()
  ];

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const i = ids.indexOf(row[0]);
    if (i >= 0) sh.getRange(i + 2, 1, 1, HEAD.length).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true });
}

function doGet(e) {
  if ((e.parameter.key || '') !== READ_KEY) return out_({ error: 'key' });
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  const rows = n > 0
    ? sh.getRange(2, 1, n, HEAD.length).getValues().map(r => {
        const o = {};
        HEAD.forEach((h, i) => { o[h] = (typeof r[i] === 'string' && r[i][0] === "'") ? r[i].slice(1) : r[i]; });
        return o;
      })
    : [];
  return out_({ now: Date.now(), rows: rows });
}

// Ручне очищення: виберіть clearBoard у меню над редактором і натисніть «Виконати».
function clearBoard() {
  const sh = sheet_();
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  Logger.log('Табло очищено. Таблиця: ' + sh.getParent().getUrl());
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
