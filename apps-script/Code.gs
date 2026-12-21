/**
 * Budget app backend.
 * Paste this whole file into your budget sheet: Extensions > Apps Script.
 * (If that page does not open because several Google accounts are signed in, make a new project at
 * script.google.com instead and fill in SHEET_ID below.)
 * Then Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * The app talks only to this script. It reads totals from the "Widget data" tab
 * and writes rows to the "Transactions" tab (Date, Description, Category, Type, Amount).
 */
const TX = 'Transactions', SUMMARY = 'Summary', DATA = 'Widget data';
// Leave empty when the script is opened from the sheet (Extensions > Apps Script).
// For a standalone script, put the sheet's ID here: the long part of its address between /d/ and /edit.
const SHEET_ID = '';
const book_ = () => SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID);

function doGet() {
  return reply_(function () { return state_(); });
}

function doPost(e) {
  return reply_(function () {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (body.action === 'add') add_(body);
      else if (body.action === 'delete') remove_(body);
      else if (body.action === 'balance') balance_(body);
      else if (body.action !== 'read') throw new Error('Unknown action');
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return state_();
  });
}

function reply_(fn) {
  let out;
  try {
    out = fn();
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// A day as yyyy-mm-dd, from a Date or a sheet day number
function day_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  if (typeof v === 'number' && v > 20000 && v < 80000) return Utilities.formatDate(new Date(Math.round((v - 25569) * 86400000)), 'UTC', 'yyyy-MM-dd');
  return String(v || '');
}

function number_(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v || '').replace(/[^\d.-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function categories_() {
  return book_().getSheetByName(SUMMARY).getRange('A13:A20').getValues()
    .map(function (r) { return String(r[0]).trim(); }).filter(String);
}

function state_() {
  const ss = book_(), tz = ss.getSpreadsheetTimeZone();
  const data = ss.getSheetByName(DATA).getRange('A2:F30').getValues();
  const get = function (key) { const r = data.filter(function (r) { return r[0] === key; })[0]; return r ? r[1] : ''; };
  const sheet = ss.getSheetByName(TX), last = sheet.getLastRow();
  const rows = last >= 2 ? sheet.getRange(2, 1, last - 1, 5).getValues() : [];
  const tx = [];
  rows.forEach(function (r, i) {
    if (r[4] === '' || r[4] === null) return;
    tx.push({ row: i + 2, date: day_(r[0], tz), name: String(r[1]), category: String(r[2]), type: String(r[3]), amount: number_(r[4]) });
  });
  tx.sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : b.row - a.row; });
  const start = get('start');
  return {
    month: day_(get('month'), tz),
    start: start === '' || start === null ? null : number_(start),
    left: number_(get('left')),
    spent: number_(get('spent')),
    income: number_(get('income')),
    incomplete: number_(get('incomplete')),
    categories: data.filter(function (r) { return r[0] === 'cat' && r[1]; }).map(function (r) { return { name: String(r[1]), amount: number_(r[2]) }; }),
    transactions: tx.slice(0, 80),
    sheetUrl: ss.getUrl(),
  };
}

function add_(b) {
  const cache = CacheService.getScriptCache(), id = b.id ? 'add_' + String(b.id).slice(0, 60) : '';
  if (id && cache.get(id)) return; // already saved: a retry of the same entry
  const amount = Math.round(Number(b.amount) * 100) / 100;
  if (!(amount > 0) || amount >= 10000000) throw new Error('The amount must be above 0');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(b.date || ''));
  if (!m) throw new Error('The date is not valid');
  const type = b.type === 'Income' ? 'Income' : 'Expense';
  let name = String(b.name || '').replace(/\s+/g, ' ').trim().slice(0, 100) || (type === 'Income' ? 'Money in' : 'Expense');
  if (/^[=+\-@]/.test(name)) name = "'" + name; // keep text as text, never a formula
  const category = type === 'Income' ? '' : (categories_().indexOf(b.category) >= 0 ? b.category : '');
  const serial = Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 + 25569;

  const sheet = book_().getSheetByName(TX);
  const last = Math.max(sheet.getLastRow(), 1);
  const values = sheet.getRange(1, 1, last, 5).getValues();
  let row = 1;
  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i].some(function (v) { return v !== '' && v !== null; })) { row = i + 1; break; }
  }
  row += 1;
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
  const range = sheet.getRange(row, 1, 1, 5);
  range.setValues([[serial, name, category, type, amount]]);
  sheet.getRange(row, 1).setNumberFormat('dd/mm/yyyy');
  sheet.getRange(row, 5).setNumberFormat('€#,##0.00');
  if (id) cache.put(id, String(row), 21600);
}

function remove_(b) {
  const sheet = book_().getSheetByName(TX), row = Number(b.row);
  if (!(row >= 2) || row > sheet.getLastRow()) throw new Error('That row is no longer there. Pull to refresh.');
  const r = sheet.getRange(row, 1, 1, 5).getValues()[0];
  const same = String(r[1]).replace(/^'/, '') === String(b.name).replace(/^'/, '') && Math.abs(number_(r[4]) - Number(b.amount)) < 0.005;
  if (!same) throw new Error('The sheet changed since the last update. Refresh and try again.');
  sheet.getRange(row, 1, 1, 5).clearContent();
}

function balance_(b) {
  const v = Math.round(Number(b.value) * 100) / 100;
  if (!isFinite(v) || Math.abs(v) >= 100000000) throw new Error('The balance is not a number');
  book_().getSheetByName(SUMMARY).getRange('B4').setValue(v);
}
