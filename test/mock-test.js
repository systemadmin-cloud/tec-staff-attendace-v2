/* Mock Apps Script test harness for the attendance month-sheet repair logic. */
'use strict';

const fs = require('fs');
const path = require('path');
const vm = require('vm');

/* ----------------------------- mock sheet ----------------------------- */

class Cell {
  constructor() { this.v = ''; this.f = ''; this.bg = '#ffffff'; this.fmt = 'General'; }
}

class MockRange {
  constructor(sheet, row, col, nRows, nCols) {
    this.sheet = sheet; this.row = row; this.col = col;
    this.nRows = nRows; this.nCols = nCols;
  }
  _each(fn) {
    for (let r = 0; r < this.nRows; r++) {
      for (let c = 0; c < this.nCols; c++) {
        fn(this.sheet._cell(this.row + r, this.col + c), r, c);
      }
    }
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.nRows; r++) {
      const row = [];
      for (let c = 0; c < this.nCols; c++) row.push(this.sheet._cell(this.row + r, this.col + c).v);
      out.push(row);
    }
    return out;
  }
  getDisplayValues() {
    const out = [];
    for (let r = 0; r < this.nRows; r++) {
      const row = [];
      for (let c = 0; c < this.nCols; c++) row.push(this.sheet._display(this.sheet._cell(this.row + r, this.col + c)));
      out.push(row);
    }
    return out;
  }
  getDisplayValue() { return this.sheet._display(this.sheet._cell(this.row, this.col)); }
  getValue() { return this.sheet._cell(this.row, this.col).v; }
  getFormula() { return this.sheet._cell(this.row, this.col).f; }
  setValues(values) {
    for (let r = 0; r < this.nRows; r++) {
      for (let c = 0; c < this.nCols; c++) {
        const cell = this.sheet._cell(this.row + r, this.col + c);
        let v = values[r] ? values[r][c] : '';
        if (v === null || v === undefined) v = '';
        if (typeof v === 'string' && v.charAt(0) === '=') { cell.f = v; cell.v = ''; }
        else { cell.v = v; cell.f = ''; }
      }
    }
    return this;
  }
  setValue(v) { return this.setValues([[v]]); }
  setNumberFormat(fmt) { this._each(cell => { cell.fmt = fmt; }); return this; }
  setNumberFormats(fmts) {
    for (let r = 0; r < this.nRows; r++) for (let c = 0; c < this.nCols; c++) this.sheet._cell(this.row + r, this.col + c).fmt = fmts[r][c];
    return this;
  }
  setBackground(color) { this._each(cell => { cell.bg = color; }); return this; }
  getBackgrounds() {
    const out = [];
    for (let r = 0; r < this.nRows; r++) {
      const row = [];
      for (let c = 0; c < this.nCols; c++) row.push(this.sheet._cell(this.row + r, this.col + c).bg);
      out.push(row);
    }
    return out;
  }
  clearContent() { this._each(cell => { cell.v = ''; cell.f = ''; }); return this; }
  clearFormat() { this._each(cell => { cell.bg = '#ffffff'; cell.fmt = 'General'; }); return this; }
  merge() { return this; }
  breakApart() { return this; }
  setBorder() { return this; }
  setHorizontalAlignment() { return this; }
  setVerticalAlignment() { return this; }
  setFontWeight() { return this; }
  setWrap() { return this; }
}

class MockSheet {
  constructor(name, rows = 1000, cols = 400) {
    this.name = name; this.maxRows = rows; this.maxCols = cols;
    this.cells = [];
    this.frozenRows = 0; this.frozenCols = 0;
    this.widths = {}; this.heights = {};
    this.parent = null;
  }
  _cell(row, col) {
    if (row < 1 || col < 1) throw new Error('bad cell ' + row + ',' + col);
    while (this.cells.length < row) this.cells.push([]);
    const r = this.cells[row - 1];
    while (r.length < col) r.push(new Cell());
    return r[col - 1];
  }
  _display(cell) {
    if (cell.f) return '';                    // mock formulas are not calculated
    if (cell.v === '' || cell.v === null || cell.v === undefined) return '';
    if (cell.v instanceof Date) {
      const d = cell.v;
      const dd = String(d.getDate()).padStart(2, '0');
      const mm = String(d.getMonth() + 1).padStart(2, '0');
      const base = dd + '-' + mm + '-' + d.getFullYear();
      return String(cell.fmt).toUpperCase().indexOf('SUNDAY') !== -1 ? base + '(SUNDAY)' : base;
    }
    if (typeof cell.v === 'number' && /h{1,2}:mm/i.test(cell.fmt)) {
      const total = Math.round((cell.v % 1) * 1440);
      const h = Math.floor(total / 60), m = total % 60;
      return h + ':' + String(m).padStart(2, '0');
    }
    return String(cell.v);
  }
  getName() { return this.name; }
  getParent() { return this.parent; }
  getIndex() { return this.parent.sheets.indexOf(this) + 1; }
  getLastRow() {
    let last = 0;
    for (let r = 0; r < this.cells.length; r++) {
      const row = this.cells[r];
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (cell && (cell.v !== '' || cell.f)) { last = r + 1; break; }
      }
    }
    return last;
  }
  getLastColumn() {
    let last = 0;
    for (let r = 0; r < this.cells.length; r++) {
      const row = this.cells[r];
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (cell && (cell.v !== '' || cell.f)) last = Math.max(last, c + 1);
      }
    }
    return last;
  }
  getMaxRows() { return this.maxRows; }
  getMaxColumns() { return this.maxCols; }
  getRange(row, col, nRows = 1, nCols = 1) { return new MockRange(this, row, col, nRows, nCols); }
  appendRow(values) { const r = this.getLastRow() + 1; this.getRange(r, 1, 1, values.length).setValues([values]); }
  insertColumnsAfter(after, count) { this.maxCols += count; }
  insertRowsAfter(after, count) { this.maxRows += count; }
  setColumnWidths() {}
  setColumnWidth() {}
  setRowHeight() {}
  getColumnWidth() { return 62; }
  getRowHeight() { return 21; }
  setFrozenRows(n) { this.frozenRows = n; }
  setFrozenColumns(n) { this.frozenCols = n; }
  getFrozenRows() { return this.frozenRows; }
  getFrozenColumns() { return this.frozenCols; }
  setTabColor() {}
}

class MockSpreadsheet {
  constructor(name) {
    this.name = name || 'Mock Spreadsheet';
    this.sheets = [];
    this.id = 'mock-id';
  }
  getId() { return this.id; }
  getSheets() { return this.sheets; }
  getSheetByName(name) { return this.sheets.find(s => s.name === name) || null; }
  getActiveSheet() { return this.sheets[0]; }
  insertSheet(name, index) {
    const sh = new MockSheet(name);
    sh.parent = this;
    if (index === undefined || index < 0 || index > this.sheets.length) this.sheets.push(sh);
    else this.sheets.splice(index, 0, sh);
    return sh;
  }
  deleteSheet(sh) { this.sheets = this.sheets.filter(s => s !== sh); }
}

/* ----------------------------- context ----------------------------- */

const ctx = {
  console, Date, Math, String, Number, Boolean, Array, Object, JSON, RegExp, Error,
  isNaN, parseInt, parseFloat,
  SpreadsheetApp: {
    BorderStyle: { SOLID: 'SOLID' },
    _active: null,
    getActiveSpreadsheet() { return this._active; },
    create(name) {
      const ss = new MockSpreadsheet(name);
      ss.insertSheet('Sheet1');
      return ss;
    },
    flush() {},
    getUi() { return { alert() {}, ButtonSet: { YES_NO: 'YES_NO', OK: 'OK' }, Button: { YES: 'YES' } }; },
  },
  DriveApp: {},
  HtmlService: {},
  UrlFetchApp: {},
  ScriptApp: {},
  ContentService: {},
  LockService: {},
  Utilities: {},
};

vm.createContext(ctx);
for (const file of ['MonthSheet.gs', 'MergeAttendance.gs', 'WebUpload.gs']) {
  const full = path.join(__dirname, '..', 'apps-script', file);
  vm.runInContext(fs.readFileSync(full, 'utf8'), ctx, { filename: file });
}

/* ----------------------------- fixtures ----------------------------- */

const DAY_HEADERS = ['In ', 'Out', 'HRS Worked', 'Late', 'L1', 'L2', 'Present', 'Absent', 'ONE ENTRY'];
const SUN_HEADERS = ['In ', 'Out', 'HRS Worked', 'Late', 'Present', 'Absent'];

function setupStaff(sh) {
  sh.getRange(2, 1, 1, 6).setValues([['S.NO', 'EMP\nCODE', 'Faculty Name', 'Dept', 'FULL TIME\n/PART TIME', 'Staff Details']]);
  sh.getRange(3, 1, 2, 6).setValues([
    [1, 56, 'PRASAD.A', 'CSE', 'FULL TIME', ''],
    [2, 42, 'KOLANJINATHAN.K', 'CSE', 'FULL TIME', ''],
  ]);
}

/** Old NOV26 shape: 31 blocks, dates 31-10..30-11, four 6-col blocks at 5/12/19/26. */
function makeOldNov(parent) {
  const sh = new MockSheet('NOV26');
  sh.parent = parent;
  const first = 7;
  let col = first;
  const blocks = [];
  const six = { 5: 1, 12: 1, 19: 1, 26: 1 };
  for (let day = 1; day <= 31; day++) {
    const hd = six[day] ? SUN_HEADERS : DAY_HEADERS;
    const dt = new Date(2026, 9, 31 + day - 1, 12, 0, 0); // Oct 31 + (day-1)
    sh.getRange(1, col).setValue(dt).setNumberFormat('dd-mm-yyyy');
    sh.getRange(2, col, 1, hd.length).setValues([hd]);
    blocks.push({ day, start: col, end: col + hd.length - 1 });
    col += hd.length;
  }
  // Red stale Sunday pattern (blocks 1/8/15/22/29) and old 6-col blocks.
  [1, 5, 8, 12, 15, 19, 22, 26, 29].forEach(d => {
    const b = blocks[d - 1];
    sh.getRange(1, b.start, 3, b.end - b.start + 1).setBackground('#ff0000');
  });
  const cons = col;
  sh.getRange(1, cons).setValue('Consolidated');
  sh.getRange(2, cons, 1, 4).setValues([['Late', 'Absent', 'In ', 'Out']]);
  setupStaff(sh);
  // Data in old blocks 1, 30, 31 for PRASAD.
  sh.getRange(3, blocks[0].start, 1, 2).setValues([[8 * 60 / 1440, 16 * 60 / 1440]]).setNumberFormat('h:mm');
  sh.getRange(3, blocks[4].start, 1, 2).setValues([[8 * 60 + 34, 16 * 60 + 34].map(m => m / 1440)]).setNumberFormat('h:mm');
  sh.getRange(3, blocks[29].start, 1, 2).setValues([[8 * 60 + 40, 17 * 60 + 41].map(m => m / 1440)]).setNumberFormat('h:mm');
  sh.getRange(3, blocks[30].start, 1, 2).setValues([[8 * 60 + 31, 13 * 60 + 27].map(m => m / 1440)]).setNumberFormat('h:mm');
  return sh;
}

/** Old DEC26 shape: 30 blocks, dates 01-12..30-12, six-col blocks at 5/12/19/26. */
function makeOldDec(parent) {
  const sh = new MockSheet('DEC26');
  sh.parent = parent;
  const first = 7;
  let col = first;
  const blocks = [];
  const six = { 5: 1, 12: 1, 19: 1, 26: 1 };
  for (let day = 1; day <= 30; day++) {
    const hd = six[day] ? SUN_HEADERS : DAY_HEADERS;
    const dt = new Date(2026, 11, day, 12, 0, 0);
    sh.getRange(1, col).setValue(dt).setNumberFormat(six[day] ? 'dd-mm-yyyy"(SUNDAY)"' : 'dd-mm-yyyy');
    sh.getRange(2, col, 1, hd.length).setValues([hd]);
    blocks.push({ day, start: col, end: col + hd.length - 1 });
    col += hd.length;
  }
  [5, 12, 19, 26].forEach(d => {
    const b = blocks[d - 1];
    sh.getRange(1, b.start, 3, b.end - b.start + 1).setBackground('#ff0000');
  });
  const cons = col;
  sh.getRange(1, cons).setValue('Consolidated');
  sh.getRange(2, cons, 1, 4).setValues([['Late', 'Absent', 'In ', 'Out']]);
  setupStaff(sh);
  // Data in old block 1 for KOLANJINATHAN and block 30 for PRASAD.
  sh.getRange(4, blocks[0].start, 1, 2).setValues([[9 * 60 / 1440, 17 * 60 / 1440]]).setNumberFormat('h:mm');
  sh.getRange(4, blocks[29].start, 1, 2).setValues([[10 * 60 / 1440, 18 * 60 / 1440]]).setNumberFormat('h:mm');
  return sh;
}

/* ----------------------------- assertions ----------------------------- */

let failed = 0;
function ok(cond, label, extra) {
  if (cond) console.log('PASS', label);
  else { failed++; console.log('FAIL', label, extra === undefined ? '' : extra); }
}
function eq(a, b, label) { ok(a === b, label, 'got=' + a + ' want=' + b); }

function blockWidth(b) { return b.end - b.start + 1; }

/* ----------------------------- tests ----------------------------- */

eq(ctx.colLetter_(7), 'G', 'colLetter_(7)');
eq(ctx.daysInMonth_(2026, 11), 30, 'Nov 2026 has 30 days');
eq(ctx.daysInMonth_(2026, 12), 31, 'Dec 2026 has 31 days');
eq(ctx.daysInMonth_(2024, 2), 29, 'Feb 2024 has 29 days');
eq(ctx.daysInMonth_(2026, 2), 28, 'Feb 2026 has 28 days');
ok(ctx.isSunday_(2026, 11, 1), '01-11-2026 is Sunday');
ok(ctx.isSunday_(2026, 12, 6), '06-12-2026 is Sunday');
ok(!ctx.isSunday_(2026, 12, 5), '05-12-2026 is Saturday');
eq(ctx.parseMonthName_("NOV'26").month, 11, "parseMonthName_ NOV'26");
eq(ctx.parseMonthName_('July26').month, 7, 'parseMonthName_ July26');

const mNov = ctx.buildMonthModel_(2026, 11, {});
eq(mNov.blocks.length, 30, 'model Nov blocks');
eq(mNov.consStart, 262, 'model Nov consStart');
[mNov.blocks[0], mNov.blocks[7], mNov.blocks[14], mNov.blocks[21], mNov.blocks[28]].forEach(b => eq(blockWidth(b), 6, 'Nov Sunday width day ' + b.day));
eq(blockWidth(mNov.blocks[1]), 9, 'Nov working width day 2');
eq(mNov.blocks[29].date.getDate(), 30, 'Nov day 30 date');
eq(mNov.blocks[29].date.getMonth(), 10, 'Nov day 30 month');

const mDec = ctx.buildMonthModel_(2026, 12, {});
eq(mDec.blocks.length, 31, 'model Dec blocks');
eq(mDec.consStart, 274, 'model Dec consStart');
[5, 12, 19, 26].forEach(d => eq(blockWidth(mDec.blocks[d]), 6, 'Dec Sunday width day ' + (d + 1)));

const mFeb = ctx.buildMonthModel_(2024, 2, {});
eq(mFeb.blocks.length, 29, 'model Feb 2024 leap');
// 1 Feb 2024 is a Thursday, so Sundays are 4, 11, 18 and 25.
[3, 10, 17, 24].forEach(d => eq(blockWidth(mFeb.blocks[d]), 6, 'Feb 2024 Sunday day ' + (d + 1)));
eq(blockWidth(mFeb.blocks[0]), 9, 'Feb 2024 day 1 Thursday is a working day');

const ss = new MockSpreadsheet('Test');
ctx.SpreadsheetApp._active = ss;
const nov = makeOldNov(ss);
ss.sheets.push(nov);
const dec = makeOldDec(ss);
ss.sheets.push(dec);

ok(!ctx.isSheetNormalized_(nov, 2026, 11), 'old NOV26 is not normalized');
ok(!ctx.isSheetNormalized_(dec, 2026, 12), 'old DEC26 is not normalized');

const beforeNov = ctx.getLayout_(nov, null);
eq(beforeNov.blocks.length, 31, 'old NOV26 has 31 blocks');
eq(beforeNov.blocks[30].date.getDate(), 30, 'old NOV26 last header is 30-11');

const rNov = ctx.repairMonthSheet_(nov, 2026, 11, { force: true });
eq(rNov.repaired, true, 'NOV26 repaired');
eq(rNov.overflow.length, 1, 'NOV26 overflow row count');
eq(rNov.overflow[0].code, '56', 'NOV26 overflow code');
eq(rNov.overflow[0].date.getMonth(), 11, 'NOV26 overflow date is December');
eq(rNov.overflow[0].date.getDate(), 1, 'NOV26 overflow date is Dec 1');
eq(Object.keys(rNov.holidays).length, 0, 'NOV26 stale Sunday pattern is not a holiday');
ok(ctx.isSheetNormalized_(nov, 2026, 11), 'repaired NOV26 is normalized');

let lay = ctx.getLayout_(nov, null);
eq(lay.blocks.length, 30, 'repaired NOV26 has 30 blocks');
eq(lay.blocks[0].date.getDate(), 1, 'repaired NOV26 first date');
eq(lay.blocks[29].date.getDate(), 30, 'repaired NOV26 last date');
eq(lay.blocks[0].start, 7, 'repaired NOV26 first block starts G');
eq(blockWidth(lay.blocks[0]), 6, 'repaired NOV26 day 1 Sunday width');
eq(blockWidth(lay.blocks[1]), 9, 'repaired NOV26 day 2 width');
eq(nov.getRange(3, lay.blocks[0].start).getDisplayValue(), '8:00', 'NOV26 day 1 In preserved');
eq(nov.getRange(3, lay.blocks[0].start + 1).getDisplayValue(), '16:00', 'NOV26 day 1 Out preserved');
eq(nov.getRange(3, lay.blocks[4].start).getDisplayValue(), '8:34', 'NOV26 day 5 In from old 6-column block');
eq(nov.getRange(3, lay.blocks[4].start + 1).getDisplayValue(), '16:34', 'NOV26 day 5 Out from old 6-column block');
eq(nov.getRange(3, lay.blocks[29].start).getDisplayValue(), '8:40', 'NOV26 day 30 In preserved');
eq(nov.getRange(3, lay.blocks[29].start + 1).getDisplayValue(), '17:41', 'NOV26 day 30 Out preserved');

const novFormula = nov.getRange(3, lay.consolidatedCol).getFormula();
ok(novFormula.indexOf(ctx.colLetter_(lay.blocks[1].start + 4) + '3') !== -1, 'NOV26 consolidated formula has day 2 L1');
ok(novFormula.indexOf(ctx.colLetter_(lay.blocks[1].start + 5) + '3') !== -1, 'NOV26 consolidated formula has day 2 L2');
ok(novFormula.indexOf(ctx.colLetter_(lay.blocks[1].start + 3) + '3') !== -1, 'NOV26 consolidated formula has day 2 Late');

// Sunday paint (top row + data rows), non-Sunday white.
eq(nov.getRange(1, lay.blocks[0].start).getBackgrounds()[0][0], '#ff0000', 'NOV26 Sunday top red');
eq(nov.getRange(3, lay.blocks[0].start).getBackgrounds()[0][0], '#ff0000', 'NOV26 Sunday data red');
eq(nov.getRange(1, lay.blocks[1].start).getBackgrounds()[0][0], '#ffffff', 'NOV26 Monday top white');

const ovSheet = ss.getSheetByName('Repair_Overflow');
ok(!!ovSheet, 'Repair_Overflow sheet created');
eq(ovSheet.getLastRow(), 2, 'Repair_Overflow has header + one row');
eq(String(ovSheet.getRange(2, 2).getValue()), 'NOV26', 'Repair_Overflow source');
eq(ovSheet.getRange(2, 3).getDisplayValue(), '01-12-2026', 'Repair_Overflow date');

const rDec = ctx.repairMonthSheet_(dec, 2026, 12, { force: true });
eq(rDec.repaired, true, 'DEC26 repaired');
eq(rDec.overflow.length, 0, 'DEC26 no overflow');
ok(ctx.isSheetNormalized_(dec, 2026, 12), 'repaired DEC26 is normalized');
let dlay = ctx.getLayout_(dec, null);
eq(dlay.blocks.length, 31, 'repaired DEC26 has 31 blocks');
eq(dlay.blocks[0].date.getDate(), 1, 'repaired DEC26 first date');
eq(dlay.blocks[30].date.getDate(), 31, 'repaired DEC26 last date');
eq(dlay.consolidatedCol, 274, 'repaired DEC26 consolidated column');
eq(dec.getRange(4, dlay.blocks[0].start).getDisplayValue(), '9:00', 'DEC26 day 1 In preserved');
eq(dec.getRange(4, dlay.blocks[29].start).getDisplayValue(), '10:00', 'DEC26 day 30 In preserved');
[5, 12, 19, 26].forEach(d => eq(blockWidth(dlay.blocks[d]), 6, 'repaired DEC26 Sunday day ' + (d + 1)));

// Move the NOV26 overflow row into DEC26.
const moved = ctx.moveOverflowRows_(ss, rNov.overflow);
eq(moved.moved, 1, 'overflow moved to DEC26');
eq(moved.failed.length, 0, 'overflow move failed count');
eq(dec.getRange(3, dlay.blocks[0].start).getDisplayValue(), '8:31', 'DEC26 day 1 In from overflow');
eq(dec.getRange(3, dlay.blocks[0].start + 1).getDisplayValue(), '13:27', 'DEC26 day 1 Out from overflow');

// applyPunches_ writes day 25 into the 25th block, not an adjacent one.
const layNow = ctx.getLayout_(nov, 30);
const p = ctx.applyPunches_(nov, [{ code: '56', day: 25, in: '7:59', out: '18:00' }], 2026, 11, false);
eq(p.changes.length, 2, 'applyPunches day 25 changes');
eq(nov.getRange(3, layNow.blocks[24].start).getDisplayValue(), '7:59', 'day 25 In in block 25');
eq(nov.getRange(3, layNow.blocks[24].start + 1).getDisplayValue(), '18:00', 'day 25 Out in block 25');
eq(nov.getRange(3, layNow.blocks[29].start).getDisplayValue(), '8:40', 'day 30 data not shifted');

// Existing day 30 values are kept, not overwritten.
const kept = ctx.applyPunches_(nov, [{ code: '56', day: 30, in: '7:00', out: '19:00' }], 2026, 11, false);
eq(kept.changes.length, 0, 'existing day 30 kept');
eq(nov.getRange(3, layNow.blocks[29].start).getDisplayValue(), '8:40', 'day 30 In unchanged');

// formatSundays_ counts and paints the five November Sundays.
const sundayCount = ctx.formatSundays_(nov, 2026, 11);
eq(sundayCount, 5, 'formatSundays count');
[0, 7, 14, 21, 28].forEach(d => eq(nov.getRange(1, layNow.blocks[d].start).getBackgrounds()[0][0], '#ff0000', 'Sunday red day ' + (d + 1)));
eq(nov.getRange(1, layNow.blocks[1].start).getBackgrounds()[0][0], '#ffffff', 'non-Sunday stays white');

// ALOG month split.
const alog = [
  'No\tTMNo\tEnNo\tName\tGMNo\tMode\tIn/Out\tAntipass\tProxyWork\tDateTime',
  '1\t1\t56\tPRASAD.A\t1\tFP\tDutyOn\t0\t0\t2026-11-30 08:40:00',
  '2\t1\t56\tPRASAD.A\t1\tFP\tDutyOff\t0\t0\t2026-11-30 17:41:00',
  '3\t1\t56\tPRASAD.A\t1\tFP\tDutyOn\t0\t0\t2026-12-01 08:31:00',
  '4\t1\t56\tPRASAD.A\t1\tFP\tDutyOff\t0\t0\t2026-12-01 13:27:00',
].join('\n');
const months = ctx.parseAlog_(alog);
eq(months.length, 2, 'ALOG split into 2 months');
eq(months[0].month, 11, 'ALOG first month Nov');
eq(months[0].rows[0].day, 30, 'ALOG Nov day 30');
eq(months[0].rows[0].in, '08:40', 'ALOG Nov in');
eq(months[1].month, 12, 'ALOG second month Dec');
eq(months[1].rows[0].day, 1, 'ALOG Dec day 1');

/* ---------- a red holiday keeps its 6-column block ---------- */

const jan = new MockSheet('JAN27');
jan.parent = ss;
ss.sheets.push(jan);
setupStaff(jan);
const janModel = ctx.buildMonthModel_(2027, 1, { 5: true });
ctx.writeMonthLayout_(jan, janModel, 3, 4, {}, { setWidths: true });
ok(ctx.isSheetNormalized_(jan, 2027, 1), 'January with one holiday is normalized');
let jlay = ctx.getLayout_(jan, null);
eq(blockWidth(jlay.blocks[4]), 6, 'holiday uses 6 columns');
eq(jan.getRange(1, jlay.blocks[4].start).getBackgrounds()[0][0], '#ff0000', 'holiday is red');
eq(ctx.formatSundays_(jan, 2027, 1), 5, 'formatSundays ignores holiday');
eq(jan.getRange(1, jlay.blocks[4].start).getBackgrounds()[0][0], '#ff0000', 'holiday stays red');
ok(ctx.isSheetNormalized_(jan, 2027, 1), 'holiday sheet stays normalized');

/* ---------- an old 6-column working layout (like Oct26) ---------- */

const sep = new MockSheet('SEP26');
sep.parent = ss;
ss.sheets.push(sep);
{
  const first = 7;
  let col = first;
  const blocks = [];
  for (let day = 1; day <= 30; day++) {
    const hd = ['In ', 'Out', 'HRS Worked', 'Late', 'Present', 'Absent'];
    const dt = new Date(2026, 8, day, 12, 0, 0);
    sep.getRange(1, col).setValue(dt).setNumberFormat('dd-mm-yyyy');
    sep.getRange(2, col, 1, 6).setValues([hd]);
    blocks.push({ start: col });
    col += 6;
  }
  sep.getRange(1, col).setValue('Consolidated');
  sep.getRange(2, col, 1, 4).setValues([['Late', 'Absent', 'In ', 'Out']]);
  setupStaff(sep);
  sep.getRange(3, blocks[14].start, 1, 2).setValues([[9 * 60 / 1440, 18 * 60 / 1440]]).setNumberFormat('h:mm');
}
ok(!ctx.isSheetNormalized_(sep, 2026, 9), 'old 6-column SEP26 needs repair');
const rSep = ctx.repairMonthSheet_(sep, 2026, 9, { force: true });
eq(rSep.repaired, true, 'SEP26 repaired');
ok(ctx.isSheetNormalized_(sep, 2026, 9), 'repaired SEP26 is normalized');
let slay = ctx.getLayout_(sep, null);
eq(slay.blocks.length, 30, 'repaired SEP26 has 30 blocks');
eq(blockWidth(slay.blocks[14]), 9, 'repaired SEP26 working block is 9 columns');
eq(sep.getRange(3, slay.blocks[14].start).getDisplayValue(), '9:00', 'SEP26 day 15 In preserved');
eq(sep.getRange(3, slay.blocks[14].start + 1).getDisplayValue(), '18:00', 'SEP26 day 15 Out preserved');

/* ---------- an imported matrix tab is never treated as a month tab ---------- */

const matrix = new MockSheet("NOV'26");
matrix.parent = ss;
matrix.getRange(1, 1).setValue('THANGAVELU ENGINEERING COLLEGE');
matrix.getRange(2, 1).setValue('Daily Attendance - November 2026');
matrix.getRange(5, 1, 1, 6).setValues([['S.NO', 'EMP\nCODE', 'Faculty Name', 'Dept', 'FULL TIME\n/PART TIME', 'Staff Details']]);
ss.sheets.push(matrix);
ok(ctx.isMatrixSheet_(matrix), 'matrix tab detected');
ok(ctx.findMonthSheet_(ss, 2026, 11) === nov, 'findMonthSheet_ skips the matrix tab');
const monthNames = ctx.listMonthSheets_(ss).map(x => x.sheet.getName());
ok(monthNames.indexOf("NOV'26") === -1, 'listMonthSheets_ skips the matrix tab');
ok(monthNames.indexOf('NOV26') !== -1, 'listMonthSheets_ keeps the real NOV26');

console.log(failed ? '\n' + failed + ' TEST(S) FAILED' : '\nALL TESTS PASSED');
process.exit(failed ? 1 : 0);
