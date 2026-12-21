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
      else if (body.action === 'update') update_(body);
      else if (body.action === 'category') category_(body);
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

// The category table on Summary starts at row 13 and ends with "No category" and "Total"
const FIRST = 13, MAX_CATS = 20;
function table_() {
  const sum = book_().getSheetByName(SUMMARY);
  const names = sum.getRange(FIRST, 1, MAX_CATS + 2, 1).getValues().map(function (r) { return String(r[0]).trim(); });
  const end = names.indexOf('No category');
  if (end < 1) throw new Error('The category table on Summary has another shape');
  return { sum: sum, names: names.slice(0, end), noCat: FIRST + end, total: FIRST + end + 1 };
}
function categories_() { return table_().names; }

function state_() {
  const ss = book_(), tz = ss.getSpreadsheetTimeZone();
  const data = ss.getSheetByName(DATA).getRange('A2:F60').getValues();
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
    categories: data.filter(function (r) { return r[0] === 'cat' && r[1]; }).map(function (r) { return { name: String(r[1]), amount: number_(r[2]), color: /^#[0-9a-f]{6}$/i.test(String(r[3])) ? String(r[3]) : '' }; }),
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
  const values = rowValues_(b, amount, m);

  const sheet = book_().getSheetByName(TX);
  const last = Math.max(sheet.getLastRow(), 1);
  const filled = sheet.getRange(1, 1, last, 5).getValues();
  let row = 1;
  for (let i = filled.length - 1; i >= 0; i--) {
    if (filled[i].some(function (v) { return v !== '' && v !== null; })) { row = i + 1; break; }
  }
  row += 1;
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
  const range = sheet.getRange(row, 1, 1, 5);
  range.setValues([values]);
  sheet.getRange(row, 1).setNumberFormat('dd/mm/yyyy');
  sheet.getRange(row, 5).setNumberFormat('€#,##0.00');
  if (id) cache.put(id, String(row), 21600);
}

// One row of Transactions: [date, description, category, type, amount]
function rowValues_(b, amount, m) {
  const type = b.type === 'Income' ? 'Income' : 'Expense';
  let name = String(b.name || '').replace(/\s+/g, ' ').trim().slice(0, 100) || (type === 'Income' ? 'Money in' : 'Expense');
  if (/^[=+\-@]/.test(name)) name = "'" + name; // keep text as text, never a formula
  const category = type === 'Income' ? '' : (categories_().indexOf(b.category) >= 0 ? b.category : '');
  return [Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 + 25569, name, category, type, amount];
}

// The row must still hold what the app showed, so a sheet edited elsewhere is never overwritten by mistake
function checkRow_(sheet, b) {
  const row = Number(b.row);
  if (!(row >= 2) || row > sheet.getLastRow()) throw new Error('That row is no longer there. Refresh and try again.');
  const r = sheet.getRange(row, 1, 1, 5).getValues()[0];
  const same = String(r[1]).replace(/^'/, '') === String(b.wasName).replace(/^'/, '') && Math.abs(number_(r[4]) - Number(b.wasAmount)) < 0.005;
  if (!same) throw new Error('The sheet changed since the last update. Refresh and try again.');
  return row;
}

function update_(b) {
  const sheet = book_().getSheetByName(TX), row = checkRow_(sheet, b);
  const amount = Math.round(Number(b.amount) * 100) / 100;
  if (!(amount > 0) || amount >= 10000000) throw new Error('The amount must be above 0');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(b.date || ''));
  if (!m) throw new Error('The date is not valid');
  sheet.getRange(row, 1, 1, 5).setValues([rowValues_(b, amount, m)]);
  sheet.getRange(row, 1).setNumberFormat('dd/mm/yyyy');
  sheet.getRange(row, 5).setNumberFormat('€#,##0.00');
}

function remove_(b) {
  if (b.wasName === undefined) { b.wasName = b.name; b.wasAmount = b.amount; }
  const sheet = book_().getSheetByName(TX), row = checkRow_(sheet, b);
  sheet.getRange(row, 1, 1, 5).clearContent();
}

function balance_(b) {
  const v = Math.round(Number(b.value) * 100) / 100;
  if (!isFinite(v) || Math.abs(v) >= 100000000) throw new Error('The balance is not a number');
  book_().getSheetByName(SUMMARY).getRange('B4').setValue(v);
}

// ---- categories: add, rename, recolour, remove ----
function category_(b) {
  const t = table_(), names = t.names.slice(), colors = colors_(t);
  const keep = b.keep && typeof b.keep === 'object' ? b.keep : {};
  names.forEach(function (n, i) { if (!colors[i] && /^#[0-9a-f]{6}$/i.test(String(keep[n] || ''))) colors[i] = String(keep[n]).toUpperCase(); });
  const clean = function (v) {
    const n = String(v || '').replace(/\s+/g, ' ').trim().slice(0, 40);
    if (!n) throw new Error('Give the category a name');
    if (/^[=+\-@']/.test(n)) throw new Error('A name cannot start with = + - @ or \'');
    if (/^(no category|total)$/i.test(n)) throw new Error('That name is taken by the sheet');
    return n;
  };
  const at = function (n) { const i = names.indexOf(n); if (i < 0) throw new Error('No category is called “' + n + '”'); return i; };
  const taken = function (n, except) { if (names.some(function (x, i) { return i !== except && x.toLowerCase() === n.toLowerCase(); })) throw new Error('There is already a category called “' + n + '”'); };
  const color = /^#[0-9a-f]{6}$/i.test(String(b.color || '')) ? String(b.color).toUpperCase() : '';
  if (b.op === 'add') {
    const n = clean(b.name);
    taken(n, -1);
    if (names.length >= MAX_CATS) throw new Error('Up to ' + MAX_CATS + ' categories fit');
    const other = names.findIndex(function (x) { return x.toLowerCase() === 'other'; });
    const i = other >= 0 ? other : names.length; // new ones go before "Other"
    names.splice(i, 0, n); colors.splice(i, 0, color);
  } else if (b.op === 'rename') {
    const i = at(b.name), n = clean(b.to);
    taken(n, i);
    retag_(names[i], n);
    names[i] = n;
  } else if (b.op === 'color') {
    colors[at(b.name)] = color;
  } else if (b.op === 'remove') {
    const i = at(b.name);
    if (names.length <= 1) throw new Error('Keep at least one category');
    retag_(names[i], '');
    names.splice(i, 1); colors.splice(i, 1);
  } else if (b.op === 'move') {
    const i = at(b.name), j = i + (b.by < 0 ? -1 : 1);
    if (j < 0 || j >= names.length) return;
    names.splice(j, 0, names.splice(i, 1)[0]); colors.splice(j, 0, colors.splice(i, 1)[0]);
  } else throw new Error('Unknown category action');
  write_(t, names, colors);
}

function colors_(t) {
  return t.sum.getRange(FIRST, 4, t.names.length, 1).getBackgrounds().map(function (r) {
    const c = String(r[0]).toUpperCase();
    return c === '#FFFFFF' || c === '#FFFFFFFF' ? '' : c;
  });
}

// Every transaction tagged with one category moves to another ('' = No category)
function retag_(from, to) {
  const sheet = book_().getSheetByName(TX), last = sheet.getLastRow();
  if (last < 2) return;
  const range = sheet.getRange(2, 3, last - 1, 1), v = range.getValues();
  let changed = false;
  v.forEach(function (r) { if (String(r[0]) === from) { r[0] = to; changed = true; } });
  if (changed) range.setValues(v);
}

// Rewrites the category table on Summary, the Category dropdown on Transactions and the block the widget reads
function write_(t, names, colors) {
  const sum = t.sum, n = names.length, noCat = FIRST + n, total = noCat + 1, oldTotal = t.total;
  // formats travel with the rows: category rows look like the first one, the two last rows like before
  const keep = sum.getRange(t.noCat, 1, 2, 3);
  const spare = sum.getRange(FIRST, 20, 2, 3); // columns T:V, empty, used for a moment only
  keep.copyTo(spare, { formatOnly: true });
  const bottom = Math.max(oldTotal, total);
  sum.getRange(FIRST, 1, bottom - FIRST + 1, 3).clearContent();
  sum.getRange(FIRST, 4, bottom - FIRST + 1, 1).setBackground(null);
  sum.getRange(FIRST, 1, 1, 3).copyTo(sum.getRange(FIRST, 1, n, 3), { formatOnly: true });
  spare.copyTo(sum.getRange(noCat, 1, 2, 3), { formatOnly: true });
  spare.clearFormat();
  if (oldTotal > total) sum.getRange(total + 1, 1, oldTotal - total, 3).clearFormat();
  const rows = names.map(function (name, i) {
    const r = FIRST + i;
    return [name,
      '=SUMIFS(Transactions!$E$2:$E,Transactions!$D$2:$D,"Expense",Transactions!$C$2:$C,$A' + r + ',Transactions!$A$2:$A,">="&$B$6,Transactions!$A$2:$A,"<"&EDATE($B$6,1))',
      '=IF($B$' + total + '=0,0,B' + r + '/$B$' + total + ')'];
  });
  rows.push(['No category', '=ROUND(B7-SUM(B' + FIRST + ':B' + (noCat - 1) + '),2)', '=IF($B$' + total + '=0,0,B' + noCat + '/$B$' + total + ')']);
  rows.push(['Total', '=SUM(B' + FIRST + ':B' + noCat + ')', '=SUM(C' + FIRST + ':C' + noCat + ')']);
  sum.getRange(FIRST, 1, rows.length, 3).setValues(rows);
  colors.forEach(function (c, i) { if (c) sum.getRange(FIRST + i, 4).setBackground(c); });

  const tx = book_().getSheetByName(TX);
  const rule = SpreadsheetApp.newDataValidation().requireValueInRange(sum.getRange('A' + FIRST + ':A' + (noCat - 1)), true).setAllowInvalid(false).build();
  tx.getRange(2, 3, tx.getMaxRows() - 1, 1).setDataValidation(rule);

  // the widget's tab: categories, then 6 months, then the latest rows
  const data = book_().getSheetByName(DATA), start = 9;
  const block = [];
  for (let i = 0; i <= n; i++) block.push(['cat', '=Summary!A' + (FIRST + i), '=Summary!B' + (FIRST + i), i < n ? colors[i] || '' : '', '', '']);
  block.push(['', '', '', '', '', '']);
  for (let i = 0; i < 6; i++) block.push(['past', '=Summary!E' + (FIRST + i), '=Summary!F' + (FIRST + i), '=Summary!G' + (FIRST + i), '', '']);
  block.push(['Latest 20 rows', '', '', '', '', '']);
  block.push(['tx', '=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER(Transactions!A2:E,Transactions!A2:A<>"",Transactions!E2:E<>""),1,FALSE,FILTER(ROW(Transactions!A2:A),Transactions!A2:A<>"",Transactions!E2:E<>""),FALSE),20,5),"")', '', '', '', '']);
  const need = start + block.length + 20;
  if (data.getMaxRows() < need) data.insertRowsAfter(data.getMaxRows(), need - data.getMaxRows());
  data.getRange(start, 1, data.getMaxRows() - start + 1, 6).clearContent();
  data.getRange(start, 1, block.length, 6).setValues(block);
  // plain numbers and yyyy-mm-dd dates, as the widget reads them
  const past = start + n + 2, txRow = past + 7;
  data.getRange(start, 3, n + 1, 1).setNumberFormat('0.00');
  data.getRange(past, 2, 6, 1).setNumberFormat('yyyy-mm-dd');
  data.getRange(past, 3, 6, 2).setNumberFormat('0.00');
  data.getRange(txRow, 2, 20, 1).setNumberFormat('yyyy-mm-dd');
  data.getRange(txRow, 6, 20, 1).setNumberFormat('0.00');
}
