/**
 * MonthSheet.gs - month layout, repair, Sundays, month creation and Excel export.
 * Works with MergeAttendance.gs and WebUpload.gs.
 *
 * Main fixes:
 *  - Each month sheet is rebuilt with exactly the right number of day blocks.
 *    NOV26 no longer keeps a 31st block and DEC26 gets its missing 31st block.
 *  - Date headers are written at 12:00 noon so timezone conversion cannot move
 *    them one day back.
 *  - Sundays are calculated from the real calendar for every month/year and the
 *    whole Sunday block (header + every staff row) is painted red.
 *  - Working days use 9 columns; Sundays use 6.
 *  - Consolidated "Late" can total Late + L1 + L2 (see LATE_TOTAL_MODE).
 */

var MONTHS_ = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY',
               'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];

var MONTH_LAYOUT = {
  AUTO_CREATE: true,

  STAFF_COLS: 6,
  STAFF_HEADERS: ['S.NO', 'EMP\nCODE', 'Faculty Name', 'Dept', 'FULL TIME\n/PART TIME', 'Staff Details'],

  DAY_HEADERS: ['In ', 'Out', 'HRS Worked', 'Late', 'L1', 'L2', 'Present', 'Absent', 'ONE ENTRY'],
  SUNDAY_HEADERS: ['In ', 'Out', 'HRS Worked', 'Late', 'Present', 'Absent'],
  HOLIDAY_HEADERS: ['In ', 'Out', 'HRS Worked', 'Late', 'Present', 'Absent'],
  CONSOLIDATED_HEADERS: ['Late', 'Absent', 'In ', 'Out'],

  LATE_AFTER: '08:30:00',
  L1_START: '08:31',
  L1_END: '08:45',
  L2_START: '08:46',

  SUNDAY_COLOR: '#ff0000',
  HOLIDAY_COLOR: '#ff0000',
  CONSOLIDATED_COLOR: '#8db3e2',
  HEADER_COLOR: '#ffffff',

  // 'LATE_PLUS_L1_L2' = consolidated Late = SUM(all Late) + SUM(all L1) + SUM(all L2)
  // 'L1_L2_ONLY'      = consolidated Late = SUM(all L1) + SUM(all L2)
  // 'LATE_ONLY'       = old behaviour, only the daily Late column
  LATE_TOTAL_MODE: 'LATE_PLUS_L1_L2',

  // Preserve old red non-Sunday holiday blocks. A repeating every-7-days red
  // pattern (left over from an old month's Sundays) is ignored.
  KEEP_RED_HOLIDAYS: true
};

/* ------------------------- names and dates ------------------------- */

function monthSheetName_(year, month) {
  return MONTHS_[month - 1].slice(0, 3) + String(year).slice(2);
}

/** "NOV26", "Oct26", "July26" -> {year, month}; anything else -> null. */
function parseMonthName_(name) {
  var m = clean_(name).match(/^([A-Z]{3})[A-Z]*(\d{2})$/);
  if (!m) return null;
  for (var i = 0; i < 12; i++) {
    if (MONTHS_[i].slice(0, 3) === m[1]) return { year: 2000 + Number(m[2]), month: i + 1 };
  }
  return null;
}

function daysInMonth_(year, month) { return new Date(year, month, 0).getDate(); }
function isSunday_(year, month, day) { return new Date(year, month - 1, day).getDay() === 0; }
function ym_(year, month) { return year * 12 + (month - 1); }

/** True for an imported HTML/Excel matrix tab, never a real month sheet. */
function isMatrixSheet_(sh) {
  try {
    if (sh.getLastRow() < 2) return false;
    var a = sh.getRange(1, 1, 2, 1).getDisplayValues();
    return String(a[0][0]).toUpperCase().indexOf('THANGAVELU') !== -1 &&
           String(a[1][0]).toLowerCase().indexOf('daily attendance') !== -1;
  } catch (e) {
    return false;
  }
}

function colLetter_(n) {
  var s = '';
  while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function getSs_() {
  var id = (typeof WEB !== 'undefined' && WEB.SHEET_ID) ? WEB.SHEET_ID : '';
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

/** A date-only helper that will not slide a day because of a timezone offset. */
function safeDate_(year, month, day) {
  return new Date(year, month - 1, day, 12, 0, 0);
}

function parseHeaderDate_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return new Date(v.getFullYear(), v.getMonth(), v.getDate(), 12, 0, 0);
  }
  var s = String(v === null || v === undefined ? '' : v).trim();
  var m = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12, 0, 0);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  return null;
}

function isRed_(hex) {
  var s = String(hex || '').toLowerCase().replace('#', '');
  if (s.length === 8) s = s.slice(-6);
  return s === 'ff0000' || s === 'f00' || s === 'red';
}

function headersEqual_(actual, expected) {
  if (!actual || actual.length !== expected.length) return false;
  for (var i = 0; i < expected.length; i++) {
    var a = String(actual[i] || '').replace(/\s+/g, ' ').trim().toUpperCase();
    var b = String(expected[i] || '').replace(/\s+/g, ' ').trim().toUpperCase();
    if (a !== b) return false;
  }
  return true;
}

/* ------------------------- layout detection ------------------------- */

/**
 * hdr = display values of the header row (the row with S.NO)
 * top = display values of the row above it (dates / "Consolidated")
 * Returns blocks [{day, start, end, inCol, outCol, date}] and consolidatedCol.
 */
function layoutFromHeaders_(hdr, top, nDays) {
  var first = CONFIG.FIRST_DAY_COL;
  var stop = hdr.length;
  var consCol = null;
  for (var c = first - 1; c < top.length; c++) {
    if (String(top[c]).toLowerCase().indexOf('consolidated') !== -1) {
      stop = c; consCol = c + 1; break;
    }
  }

  // Some older sheets lost the "Consolidated" label in the date row, but the
  // header row still ends with Late / Absent / In / Out. Use that as a fallback
  // so the final "In" is not mistaken for another day.
  if (consCol === null) {
    var last = hdr.length;
    while (last > 0 && String(hdr[last - 1]).trim() === '') last--;
    if (last >= 4 &&
        String(hdr[last - 4]).trim().toLowerCase() === 'late' &&
        String(hdr[last - 3]).trim().toLowerCase() === 'absent' &&
        String(hdr[last - 2]).trim().toLowerCase() === 'in' &&
        String(hdr[last - 1]).trim().toLowerCase() === 'out') {
      stop = last - 4;
      consCol = last - 3;                 // 1-based column of the consolidated "Late"
    }
  }
  var starts = [];
  for (c = first - 1; c < stop; c++) {
    if (String(hdr[c]).trim().toLowerCase() === 'in') starts.push(c + 1);
  }
  if (nDays && starts.length > nDays) starts = starts.slice(0, nDays);

  var blocks = starts.map(function (s, i) {
    var end;
    if (i + 1 < starts.length) end = starts[i + 1] - 1;
    else if (consCol && consCol - 1 >= s + 1) end = consCol - 1;
    else end = s + 8;
    return {
      day: i + 1, start: s, end: end, inCol: s, outCol: s + 1,
      date: parseHeaderDate_(top[s - 1]),
      headers: hdr.slice(s - 1, end)
    };
  });
  return { blocks: blocks, consolidatedCol: consCol };
}

function getLayout_(sh, nDays) {
  var start = dataStartRow_(sh);
  if (!start) throw new Error('No "S.NO" header row in ' + sh.getName());
  var hr = start - 1, last = sh.getLastColumn();
  var hdr = sh.getRange(hr, 1, 1, last).getDisplayValues()[0];
  var top = hr > 1 ? sh.getRange(hr - 1, 1, 1, last).getDisplayValues()[0] : [];
  var lay = layoutFromHeaders_(hdr, top, nDays);
  lay.headerRow = hr;
  lay.firstDataRow = start;
  lay.headerValues = hdr;
  return lay;
}

/** True when the sheet already has the current 9/6-column layout, correct dates and L1/L2. */
function isSheetNormalized_(sh, year, month) {
  var nDays = daysInMonth_(year, month);
  var lay;
  try { lay = getLayout_(sh, null); } catch (e) { return false; }
  if (!lay.consolidatedCol || lay.blocks.length !== nDays) return false;

  // Every date header must be the real date for its day number. This catches
  // the old "one day behind" sheets and any middle-of-month shift.
  for (var d = 0; d < nDays; d++) {
    var dt = lay.blocks[d].date;
    if (!dt || dt.getFullYear() !== year || dt.getMonth() !== month - 1 || dt.getDate() !== d + 1) return false;
  }

  var topRow = lay.headerRow > 1 ? lay.headerRow - 1 : lay.headerRow;
  var span = lay.headerValues.length;
  var topBg = sh.getRange(topRow, 1, 1, span).getBackgrounds()[0];
  var hdrBg = topRow === lay.headerRow ? topBg : sh.getRange(lay.headerRow, 1, 1, span).getBackgrounds()[0];

  // Working days must have the 9 standard columns. Sundays and red holidays
  // both use the 6 standard columns (a holiday has no L1 / L2).
  var sundays = 0, holidays = 0;
  for (d = 0; d < nDays; d++) {
    var b = lay.blocks[d], w = b.end - b.start + 1;
    var sun = isSunday_(year, month, b.day);
    var holiday = false;
    if (sun) {
      sundays++;
      if (w !== 6) return false;
      if (!headersEqual_(b.headers, MONTH_LAYOUT.SUNDAY_HEADERS)) return false;
    } else if (w === 6) {
      // A red 6-column non-Sunday block is a preserved holiday.
      holiday = isRed_(topBg[b.start - 1]) || isRed_(hdrBg[b.start - 1]);
      if (!holiday) return false;
      holidays++;
      if (!headersEqual_(b.headers, MONTH_LAYOUT.HOLIDAY_HEADERS)) return false;
    } else {
      if (w !== 9) return false;
      if (!headersEqual_(b.headers, MONTH_LAYOUT.DAY_HEADERS)) return false;
    }
    b.holiday = holiday;
  }

  // Consolidated headers must still be Late / Absent / In / Out.
  var cons = [];
  for (var c = 0; c < 4; c++) cons.push(String(lay.headerValues[lay.consolidatedCol - 1 + c] || '').trim().toUpperCase());
  if (cons.join('|') !== 'LATE|ABSENT|IN|OUT') return false;

  // The consolidated Late formula of the first staff row must reference every
  // daily Late / L1 / L2 cell. This is what makes an old sheet (which only
  // summed the Late column) get repaired even when its layout already looks OK.
  var formula = String(sh.getRange(lay.firstDataRow, lay.consolidatedCol).getFormula() || '').replace(/\$/g, '');
  var refSet = {};
  (formula.match(/[A-Z]{1,3}\d+/g) || []).forEach(function (r) { refSet[r] = true; });
  var workDays = nDays - sundays - holidays;
  var needLate = MONTH_LAYOUT.LATE_TOTAL_MODE !== 'L1_L2_ONLY';
  var needL1L2 = MONTH_LAYOUT.LATE_TOTAL_MODE !== 'LATE_ONLY';
  for (d = 0; d < nDays; d++) {
    b = lay.blocks[d];
    if (isSunday_(year, month, b.day)) continue;
    var rowNo = lay.firstDataRow;
    if (needLate && !refSet[colLetter_(b.start + 3) + rowNo]) return false;
    if (!b.holiday && needL1L2 &&
        (!refSet[colLetter_(b.start + 4) + rowNo] || !refSet[colLetter_(b.start + 5) + rowNo])) return false;
  }

  return workDays > 0;
}

/* ------------------------- staff rows / model ------------------------- */

/** First data row = the row after the header row that has "S.NO" in column A. */
function dataStartRow_(sh) {
  var top = sh.getRange(1, 1, Math.min(15, Math.max(sh.getLastRow(), 1)), 1).getDisplayValues();
  for (var r = 0; r < top.length; r++) {
    if (String(top[r][0]).trim().toUpperCase() === 'S.NO') return r + 2;
  }
  return null;
}

/** Last row that has a staff name or code (the sheet itself may be 1000 rows long). */
function lastStaffRow_(sh, start) {
  var n = Math.max(sh.getLastRow() - start + 1, 1);
  var v = sh.getRange(start, 2, n, 2).getValues();
  var last = start - 1;
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() !== '' || String(v[i][1]).trim() !== '') last = start + i;
  }
  return last;
}

/** Pure description of a month sheet. holidays = {dayNumber: true}. */
function buildMonthModel_(year, month, holidays) {
  var nDays = daysInMonth_(year, month), col = CONFIG.FIRST_DAY_COL, blocks = [];
  for (var d = 1; d <= nDays; d++) {
    var sun = isSunday_(year, month, d);
    var holiday = !sun && !!(holidays && holidays[d]);
    var hd = (sun || holiday) ? MONTH_LAYOUT.SUNDAY_HEADERS : MONTH_LAYOUT.DAY_HEADERS;
    blocks.push({
      day: d, sunday: sun, holiday: holiday, headers: hd,
      start: col, end: col + hd.length - 1, date: safeDate_(year, month, d)
    });
    col += hd.length;
  }
  return {
    year: year, month: month, nDays: nDays, blocks: blocks,
    consStart: col, totalCols: col + MONTH_LAYOUT.CONSOLIDATED_HEADERS.length - 1
  };
}

function lateFormula_(cell) {
  return '=IF(' + cell + '="","",IF(TIMEVALUE(TEXT(' + cell + ',"HH:MM"))>TIMEVALUE("' +
         MONTH_LAYOUT.LATE_AFTER + '"),1,""))';
}
function l1Formula_(cell) {
  return '=IF(' + cell + '="","",IF(AND(TIMEVALUE(TEXT(' + cell + ',"HH:mm"))>TIMEVALUE("' +
         MONTH_LAYOUT.L1_START + '"),TIMEVALUE(TEXT(' + cell + ',"HH:mm"))<TIMEVALUE("' +
         MONTH_LAYOUT.L1_END + '")),1,""))';
}
function l2Formula_(cell) {
  return '=IF(' + cell + '="","",IF(TIMEVALUE(TEXT(' + cell + ',"HH:MM"))>=TIMEVALUE("' +
         MONTH_LAYOUT.L2_START + '"),1,""))';
}
function presentFormula_(cell) {
  return '=IF(' + cell + '="","",IF(' + cell + '>0,1,""))';
}
function absentFormula_(cell) {
  return '=IF(' + cell + '="",1,"")';
}
function oneEntryFormula_(inCell, outCell, absentCell) {
  return '=IF(AND(OR(' + inCell + '="",' + outCell + '=""),' + absentCell + '<>1),1,"")';
}
function hrsFormula_(inCell, outCell) {
  return '=IF(COUNT(' + inCell + ',' + outCell + ')=2,' + outCell + '-' + inCell + ',"")';
}

function sumFormula_(refs) {
  return refs.length ? '=SUM(' + refs.join(',') + ')' : '=0';
}
function countFormula_(refs) {
  return refs.length ? '=COUNT(' + refs.join(',') + ')' : '=0';
}

/** Detect old red holiday blocks, ignoring a repeating old-Sunday pattern. */
function detectHolidayDays_(sh, lay, oldLastCol, year, month) {
  if (!MONTH_LAYOUT.KEEP_RED_HOLIDAYS) return {};
  var topRow = lay.headerRow > 1 ? lay.headerRow - 1 : lay.headerRow;
  var first = CONFIG.FIRST_DAY_COL;
  var bgsTop = sh.getRange(topRow, first, 1, oldLastCol - first + 1).getBackgrounds()[0];
  var bgsHdr = sh.getRange(lay.headerRow, first, 1, oldLastCol - first + 1).getBackgrounds()[0];
  var candidates = [];
  lay.blocks.forEach(function (b) {
    var red = isRed_(bgsTop[b.start - first]) || isRed_(bgsHdr[b.start - first]);
    if (red && !isSunday_(year, month, b.day)) candidates.push(b.day);
  });

  // Old NOV26/DEC26 contained a red 6-column block every 7 days left from an
  // old month template. Remove every run of red days that is exactly 7 days
  // apart (two or more blocks); an isolated red day is kept as a holiday.
  if (candidates.length >= 2) {
    candidates.sort(function (a, b) { return a - b; });
    var kept = [], i = 0;
    while (i < candidates.length) {
      var j = i;
      while (j + 1 < candidates.length && candidates[j + 1] - candidates[j] === 7) j++;
      if (j - i + 1 < 2) kept.push(candidates[i]);
      i = j + 1;
    }
    candidates = kept;
  }

  var out = {};
  candidates.forEach(function (d) { out[d] = true; });
  return out;
}

/* ------------------------- repair an existing month ------------------------- */

/**
 * Rebuilds the day/consolidated area of an existing month sheet, preserving the
 * In/Out times. Staff columns A-F are never touched.
 * Returns {repaired, overflow, holidays, oldDays}.
 */
function repairMonthSheet_(sh, year, month, opts) {
  opts = opts || {};
  if (!opts.force && isSheetNormalized_(sh, year, month)) {
    return { repaired: false, overflow: [], holidays: {}, oldDays: daysInMonth_(year, month) };
  }

  var start = dataStartRow_(sh);
  if (!start) throw new Error('No "S.NO" header row in ' + sh.getName());
  var lastRow = lastStaffRow_(sh, start);
  if (lastRow < start) return { repaired: false, overflow: [], holidays: {}, oldDays: 0 };

  var n = lastRow - start + 1, first = CONFIG.FIRST_DAY_COL;
  var oldLay = getLayout_(sh, null);
  var oldLast = sh.getLastColumn();
  var codes = sh.getRange(start, 2, n, 1).getValues();
  var names = sh.getRange(start, 3, n, 1).getValues();
  var display = sh.getRange(start, first, n, oldLast - first + 1).getDisplayValues();

  var oldTimes = [];
  for (var i = 0; i < n; i++) oldTimes[i] = {};
  oldLay.blocks.forEach(function (b) {
    var idx = b.start - first;
    for (var r = 0; r < n; r++) {
      oldTimes[r][b.day] = {
        in: parseClock_(display[r][idx]),
        out: parseClock_(display[r][idx + 1])
      };
    }
  });

  var holidays = detectHolidayDays_(sh, oldLay, oldLast, year, month);
  var model = buildMonthModel_(year, month, holidays);

  // Blocks beyond the real end of the month (for example the old NOV26 day-31
  // block) are collected BEFORE the sheet is cleared. A copy is saved to
  // Repair_Overflow so the data can never be lost, even if the target month
  // cannot be created automatically.
  var overflow = [];
  for (var day = model.nDays + 1; day <= oldLay.blocks.length; day++) {
    var dt = new Date(year, month - 1, day, 12, 0, 0);
    for (i = 0; i < n; i++) {
      var t = oldTimes[i][day];
      if (t && (t.in !== null || t.out !== null)) {
        overflow.push({
          code: normCode_(codes[i][0]), name: names[i][0], date: dt,
          in: t.in, out: t.out
        });
      }
    }
  }
  if (overflow.length) backupOverflowRows_(sh, overflow);

  if (sh.getMaxColumns() < model.totalCols) {
    sh.insertColumnsAfter(sh.getMaxColumns(), model.totalCols - sh.getMaxColumns());
  }

  var headerRow = oldLay.headerRow;
  var clearTop = headerRow > 1 ? headerRow - 1 : headerRow;
  var clearEnd = Math.max(oldLast, model.totalCols);
  var clear = sh.getRange(clearTop, first, lastRow - clearTop + 1, clearEnd - first + 1);
  clear.breakApart();
  clear.clearContent();
  clear.clearFormat();

  writeMonthLayout_(sh, model, start, lastRow, oldTimes);

  return { repaired: true, overflow: overflow, holidays: holidays, oldDays: oldLay.blocks.length };
}

function ensureMonthSheetReady_(sh, year, month, opts) {
  if (isSheetNormalized_(sh, year, month)) return { repaired: false, overflow: [], holidays: {} };
  return repairMonthSheet_(sh, year, month, opts || { force: true });
}

/**
 * Saves data that lived in extra day blocks into a visible backup tab. This is
 * called before a month is cleared, so no row can disappear during a repair.
 */
function backupOverflowRows_(sh, overflow) {
  if (!overflow || !overflow.length) return;
  var ss = sh.getParent();
  var log = ss.getSheetByName('Repair_Overflow') || ss.insertSheet('Repair_Overflow');
  if (log.getLastRow() === 0) {
    log.appendRow(['Saved at', 'Source sheet', 'Date', 'Emp code', 'Name', 'In', 'Out', 'Note']);
    log.setFrozenRows(1);
    log.getRange(1, 1, 1, 8).setFontWeight('bold');
  }
  var now = new Date();
  var rows = overflow.map(function (o) {
    return [
      now, sh.getName(), o.date, o.code, o.name,
      o.in === null || o.in === undefined ? '' : fmtClock_(o.in),
      o.out === null || o.out === undefined ? '' : fmtClock_(o.out),
      'Extra day block; moved to the correct month when possible.'
    ];
  });
  var start = log.getLastRow() + 1;
  log.getRange(start, 1, rows.length, 8).setValues(rows);
  log.getRange(start, 3, rows.length, 1).setNumberFormat('dd-mm-yyyy');
  log.getRange(start, 6, rows.length, 2).setNumberFormat('h:mm');
}

/**
 * Moves overflow rows (from a repaired month sheet) to their real month.
 * Rows already present in the target are left alone.
 * Returns {moved, kept, failed}; failed rows are already backed up by
 * backupOverflowRows_ and should be reported to the user.
 */
function moveOverflowRows_(ss, overflow) {
  var result = { moved: 0, kept: 0, failed: [] };
  if (!overflow || !overflow.length) return result;

  // Group by target month so 50 staff rows on 1 December are written in one
  // pass instead of one full-sheet read per row.
  var groups = {};
  overflow.forEach(function (o) {
    var y = o.date.getFullYear(), m = o.date.getMonth() + 1;
    var key = ym_(y, m);
    if (!groups[key]) groups[key] = { year: y, month: m, rows: [] };
    groups[key].rows.push(o);
  });

  Object.keys(groups).sort(function (a, b) { return Number(a) - Number(b); }).forEach(function (key) {
    var g = groups[key];
    var target = findMonthSheet_(ss, g.year, g.month);
    if (!target) {
      if (!canAutoCreate_(ss, g.year, g.month)) {
        result.failed = result.failed.concat(g.rows);
        return;
      }
      try {
        target = createMonthSheet_(ss, g.year, g.month);
      } catch (e) {
        result.failed = result.failed.concat(g.rows);
        return;
      }
    }
    try {
      ensureMonthSheetReady_(target, g.year, g.month, { force: true });
      var entries = g.rows.map(function (o) {
        return { code: o.code, day: o.date.getDate(), 'in': o.in, out: o.out };
      });
      var r = applyPunches_(target, entries, g.year, g.month, false);
      var movedSet = {}, unmatchedSet = {};
      r.changes.forEach(function (c) { movedSet[normCode_(c.code) + '|' + c.day] = true; });
      r.unmatched.forEach(function (c) { unmatchedSet[normCode_(c)] = true; });
      g.rows.forEach(function (o) {
        var code = normCode_(o.code);
        if (unmatchedSet[code]) { result.failed.push(o); return; }
        if (movedSet[code + '|' + o.date.getDate()]) result.moved++;
        else result.kept++;
      });
    } catch (e) {
      result.failed = result.failed.concat(g.rows);
    }
  });
  return result;
}

/* ------------------------- write the canonical layout ------------------------- */

function writeMonthLayout_(sh, model, start, lastRow, oldTimes, opts) {
  var first = CONFIG.FIRST_DAY_COL;
  var width = model.totalCols - first + 1;
  var n = lastRow - start + 1;
  var topRow = start - 2;
  var headerRow = start - 1;
  oldTimes = oldTimes || {};
  opts = opts || {};

  if (topRow > 0) {
    var top = new Array(width);
    for (var z = 0; z < width; z++) top[z] = '';
    model.blocks.forEach(function (b) { top[b.start - first] = b.date; });
    top[model.consStart - first] = 'Consolidated';
    sh.getRange(topRow, first, 1, width).setValues([top]);
    model.blocks.forEach(function (b) {
      sh.getRange(topRow, b.start)
        .setNumberFormat(b.sunday ? 'dd-mm-yyyy"(SUNDAY)"' : 'dd-mm-yyyy');
    });
  }

  var hdr = new Array(width);
  for (z = 0; z < width; z++) hdr[z] = '';
  model.blocks.forEach(function (b) {
    b.headers.forEach(function (h, i) { hdr[b.start - first + i] = h; });
  });
  MONTH_LAYOUT.CONSOLIDATED_HEADERS.forEach(function (h, i) {
    hdr[model.consStart - first + i] = h;
  });
  sh.getRange(headerRow, first, 1, width).setValues([hdr]);

  var body = [], formats = [];
  for (var r = 0; r < n; r++) {
    var row = new Array(width);
    var fmt = new Array(width);
    for (z = 0; z < width; z++) { row[z] = ''; fmt[z] = '0'; }
    var lateRefs = [], l1Refs = [], l2Refs = [], absRefs = [], inRefs = [], outRefs = [];
    var rowNo = start + r;

    model.blocks.forEach(function (b) {
      var c = b.start - first;
      var I = colLetter_(b.start) + rowNo;
      var O = colLetter_(b.start + 1) + rowNo;
      var t = oldTimes[r] && oldTimes[r][b.day];
      if (t && t.in !== null && t.in !== undefined) row[c] = t.in / 1440;
      if (t && t.out !== null && t.out !== undefined) row[c + 1] = t.out / 1440;
      row[c + 2] = hrsFormula_(I, O);
      fmt[c] = 'h:mm';
      fmt[c + 1] = 'h:mm';
      fmt[c + 2] = 'hh:mm;;"-"';

      inRefs.push(I);
      outRefs.push(O);

      if (b.sunday) {
        // Sunday: hours only, no Late / Present / Absent.
      } else if (b.holiday) {
        row[c + 3] = lateFormula_(I);
        row[c + 4] = presentFormula_(I);
        row[c + 5] = absentFormula_(I);
        lateRefs.push(colLetter_(b.start + 3) + rowNo);
        absRefs.push(colLetter_(b.start + 5) + rowNo);
      } else {
        row[c + 3] = lateFormula_(I);
        row[c + 4] = l1Formula_(I);
        row[c + 5] = l2Formula_(I);
        row[c + 6] = presentFormula_(I);
        row[c + 7] = absentFormula_(I);
        row[c + 8] = oneEntryFormula_(I, O, colLetter_(b.start + 7) + rowNo);
        lateRefs.push(colLetter_(b.start + 3) + rowNo);
        l1Refs.push(colLetter_(b.start + 4) + rowNo);
        l2Refs.push(colLetter_(b.start + 5) + rowNo);
        absRefs.push(colLetter_(b.start + 7) + rowNo);
      }
    });

    var totalLate = [];
    if (MONTH_LAYOUT.LATE_TOTAL_MODE !== 'L1_L2_ONLY') totalLate = totalLate.concat(lateRefs);
    if (MONTH_LAYOUT.LATE_TOTAL_MODE !== 'LATE_ONLY') totalLate = totalLate.concat(l1Refs, l2Refs);
    row[model.consStart - first] = sumFormula_(totalLate);
    row[model.consStart - first + 1] = sumFormula_(absRefs);
    row[model.consStart - first + 2] = countFormula_(inRefs);
    row[model.consStart - first + 3] = countFormula_(outRefs);
    body.push(row);
    formats.push(fmt);
  }

  sh.getRange(start, first, n, width).setValues(body);
  sh.getRange(start, first, n, width).setNumberFormats(formats);

  var bgTop = topRow > 0 ? topRow : headerRow;
  sh.getRange(bgTop, first, lastRow - bgTop + 1, width).setBackground(MONTH_LAYOUT.HEADER_COLOR);

  model.blocks.forEach(function (b) {
    if (topRow > 0) sh.getRange(topRow, b.start, 1, b.end - b.start + 1).merge();
    if (b.sunday || b.holiday) {
      sh.getRange(bgTop, b.start, lastRow - bgTop + 1, b.end - b.start + 1)
        .setBackground(MONTH_LAYOUT.SUNDAY_COLOR);
    }
  });

  if (topRow > 0) sh.getRange(topRow, model.consStart, 1, 4).merge();
  sh.getRange(bgTop, model.consStart, lastRow - bgTop + 1, 4)
    .setBackground(MONTH_LAYOUT.CONSOLIDATED_COLOR);

  var all = sh.getRange(bgTop, first, lastRow - bgTop + 1, width);
  all.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  all.setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(start, 3, n, 1).setHorizontalAlignment('left');
  sh.getRange(headerRow, 1, 1, model.totalCols).setFontWeight('bold').setWrap(true);
  if (topRow > 0) sh.getRange(topRow, 1, 1, model.totalCols).setFontWeight('bold');

  if (opts.setWidths) {
    sh.setColumnWidths(first, model.totalCols - first + 1, 100);
    sh.setColumnWidth(1, 55);
    sh.setColumnWidth(2, 80);
    sh.setColumnWidth(3, 340);
    sh.setColumnWidth(4, 100);
    sh.setColumnWidth(5, 90);
    sh.setColumnWidth(6, 105);
  }
  sh.setFrozenRows(headerRow);
  sh.setFrozenColumns(3);
  SpreadsheetApp.flush();
}

/* ------------------------- month list / creation ------------------------- */

function listMonthSheets_(ss) {
  var out = [];
  ss.getSheets().forEach(function (sh) {
    var p = parseMonthName_(sh.getName());
    if (p && !isMatrixSheet_(sh)) out.push({ sheet: sh, year: p.year, month: p.month });
  });
  out.sort(function (a, b) { return ym_(a.year, a.month) - ym_(b.year, b.month); });
  return out;
}

function findMonthSheet_(ss, year, month) {
  var want = ym_(year, month), list = listMonthSheets_(ss);
  for (var i = 0; i < list.length; i++) {
    if (ym_(list[i].year, list[i].month) === want) return list[i].sheet;
  }
  return null;
}

/** Only create a month newer than the newest existing month and not more than 1 month ahead. */
function canAutoCreate_(ss, year, month) {
  if (!MONTH_LAYOUT.AUTO_CREATE) return false;
  var list = listMonthSheets_(ss);
  if (!list.length) return false;
  var latest = list[list.length - 1], now = new Date();
  var t = ym_(year, month);
  return t > ym_(latest.year, latest.month) && t <= ym_(now.getFullYear(), now.getMonth() + 1) + 1;
}

/** Creates e.g. DEC26 as a new tab, same staff list as the latest earlier month. */
function createMonthSheet_(ss, year, month) {
  var name = monthSheetName_(year, month);
  var have = findMonthSheet_(ss, year, month);
  if (have) {
    ensureMonthSheetReady_(have, year, month);
    return have;
  }

  var list = listMonthSheets_(ss), tpl = null;
  list.forEach(function (x) { if (ym_(x.year, x.month) < ym_(year, month)) tpl = x.sheet; });
  if (!tpl && list.length) tpl = list[list.length - 1].sheet;
  if (!tpl) throw new Error('No earlier month sheet to copy the staff list from.');

  var tStart = dataStartRow_(tpl);
  if (!tStart) throw new Error('The template month "' + tpl.getName() + '" has no "S.NO" header row.');
  var tLast = lastStaffRow_(tpl, tStart);
  if (tLast < tStart) throw new Error('The template month "' + tpl.getName() + '" has no staff rows to copy.');
  var staff = tpl.getRange(tStart, 1, tLast - tStart + 1, MONTH_LAYOUT.STAFF_COLS).getValues();
  var n = staff.length, first = CONFIG.FIRST_DAY_COL;
  var model = buildMonthModel_(year, month, {});

  var sh = ss.insertSheet(name, tpl.getIndex() - 1);
  if (sh.getMaxColumns() < model.totalCols) {
    sh.insertColumnsAfter(sh.getMaxColumns(), model.totalCols - sh.getMaxColumns());
  }
  if (sh.getMaxRows() < 2 + n) {
    sh.insertRowsAfter(sh.getMaxRows(), 2 + n - sh.getMaxRows());
  }

  sh.getRange(2, 1, 1, MONTH_LAYOUT.STAFF_COLS).setValues([MONTH_LAYOUT.STAFF_HEADERS]);
  sh.getRange(3, 1, n, MONTH_LAYOUT.STAFF_COLS).setValues(staff);
  sh.getRange(2, 1, 1, MONTH_LAYOUT.STAFF_COLS).setFontWeight('bold').setWrap(true);
  sh.getRange(3, 3, n, 1).setHorizontalAlignment('left');

  writeMonthLayout_(sh, model, 3, 2 + n, {}, { setWidths: true });

  // Keep staff columns visually consistent with the old sheets.
  sh.getRange(1, 1, 2 + n, model.totalCols).setBorder(
    true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.setTabColor(null);
  SpreadsheetApp.flush();
  return sh;
}

/* ------------------------- Sundays red ------------------------- */

/**
 * Repaints every Sunday block red and writes the correct date header. If the
 * sheet is still in an old layout, the whole sheet is repaired first.
 */
function formatSundays_(sh, year, month) {
  if (!isSheetNormalized_(sh, year, month)) {
    var r = repairMonthSheet_(sh, year, month, { force: true });
    if (r.overflow && r.overflow.length) moveOverflowRows_(sh.getParent(), r.overflow);
    var count = 0;
    var nDays = daysInMonth_(year, month);
    for (var d = 1; d <= nDays; d++) if (isSunday_(year, month, d)) count++;
    return count;
  }

  var lay = getLayout_(sh, daysInMonth_(year, month));
  var last = lastStaffRow_(sh, lay.firstDataRow);
  var topRow = lay.headerRow > 1 ? lay.headerRow - 1 : lay.headerRow;
  var count = 0;
  lay.blocks.forEach(function (b) {
    var sun = isSunday_(year, month, b.day);
    if (topRow > 0) {
      sh.getRange(topRow, b.start).setValue(safeDate_(year, month, b.day))
        .setNumberFormat(sun ? 'dd-mm-yyyy"(SUNDAY)"' : 'dd-mm-yyyy');
    }
    if (sun) {
      sh.getRange(topRow, b.start, last - topRow + 1, b.end - b.start + 1)
        .setBackground(MONTH_LAYOUT.SUNDAY_COLOR);
      count++;
    }
  });
  return count;
}

function fixSundaysOnThisSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), ui = SpreadsheetApp.getUi();
  var sh = ss.getActiveSheet(), p = parseMonthName_(sh.getName());
  if (!p || isMatrixSheet_(sh)) { ui.alert('Open a month sheet (NOV26, Oct26 ...) first.'); return; }
  var n = formatSundays_(sh, p.year, p.month);
  ui.alert(sh.getName() + ': ' + n + ' Sunday block(s) painted red, dates corrected.');
}

/* ------------------------- repair every month ------------------------- */

function repairAllMonthSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), ui = SpreadsheetApp.getUi();
  var list = listMonthSheets_(ss);
  if (!list.length) { ui.alert('No month sheets like NOV26 / DEC26 found.'); return; }

  var answer = ui.alert('Repair all month sheets?',
    'This checks every month sheet and rebuilds its day columns so that:\n' +
    '  - the month has exactly the right number of days (30, 31, 28/29)\n' +
    '  - dates are not one day behind\n' +
    '  - every Sunday is fully red\n' +
    '  - Consolidated Late = Late + L1 + L2\n\n' +
    'Staff names, codes and In/Out times are kept. Continue?',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;

  var repaired = 0, overflow = [], lines = [];
  list.forEach(function (x) {
    var r;
    try {
      r = repairMonthSheet_(x.sheet, x.year, x.month, { force: false });
    } catch (e) {
      lines.push(x.sheet.getName() + ': ERROR - ' + e.message);
      return;
    }
    if (r.repaired) repaired++;
    if (r.overflow && r.overflow.length) overflow = overflow.concat(r.overflow);
    lines.push(x.sheet.getName() + ': ' + (r.repaired ? 'rebuilt' : 'already correct') +
               (r.overflow.length ? ', ' + r.overflow.length + ' overflow row(s)' : ''));
  });

  var settled = moveOverflowRows_(ss, overflow);

  var overflowMsg = 'No overflow rows.';
  if (overflow.length) {
    overflowMsg = overflow.length + ' row(s) were outside their month: ' +
      settled.moved + ' moved, ' + settled.kept + ' already present' +
      (settled.failed.length ? ', ' + settled.failed.length + ' could not be moved (saved in Repair_Overflow)' : '') + '.';
  }

  ui.alert('Repair complete',
    repaired + ' month sheet(s) rebuilt.\n' + overflowMsg +
    (overflow.length ? '\nA safety copy of every overflow row is in the Repair_Overflow tab.' : '') +
    '\n\n' + lines.join('\n'), ui.ButtonSet.OK);
}

/* ------------------------- Excel download ------------------------- */

var XLSX_MIME_ = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function copySheetLook_(src, dst) {
  var maxC = Math.max(src.getLastColumn(), dst.getLastColumn());
  for (var c = 1; c <= maxC; c++) {
    try { dst.setColumnWidth(c, src.getColumnWidth(c)); } catch (e) {}
  }
  var maxR = Math.max(src.getLastRow(), dst.getLastRow());
  for (var r = 1; r <= maxR; r++) {
    try { dst.setRowHeight(r, src.getRowHeight(r)); } catch (e) {}
  }
  try { dst.setFrozenRows(src.getFrozenRows()); } catch (e) {}
  try { dst.setFrozenColumns(src.getFrozenColumns()); } catch (e) {}
}

function exportSpreadsheet_(ss, sheets, fileName) {
  var temp = SpreadsheetApp.create('__export_' + fileName);
  var first = true;
  sheets.forEach(function (src) {
    var dst = src.copyTo(temp);
    dst.setName(src.getName());
    copySheetLook_(src, dst);
    first = false;
  });
  var def = temp.getSheetByName('Sheet1');
  if (def && temp.getSheets().length > 1) temp.deleteSheet(def);
  SpreadsheetApp.flush();

  var blob;
  try {
    blob = DriveApp.getFileById(temp.getId()).getAs(XLSX_MIME_);
  } catch (e) {
    var url = 'https://docs.google.com/spreadsheets/d/' + temp.getId() + '/export?format=xlsx';
    blob = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    }).getBlob();
  }
  blob.setName(fileName);
  var file = DriveApp.createFile(blob);
  try { DriveApp.getFileById(temp.getId()).setTrashed(true); } catch (e) {}
  return file;
}

function downloadMonthMatrix() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), ui = SpreadsheetApp.getUi();
  var sh = ss.getActiveSheet(), p = parseMonthName_(sh.getName());
  if (!p || isMatrixSheet_(sh)) { ui.alert('Open a month sheet (NOV26, DEC26 ...) first.'); return; }
  var ready = ensureMonthSheetReady_(sh, p.year, p.month, { force: true });
  if (ready.overflow && ready.overflow.length) moveOverflowRows_(ss, ready.overflow);
  var fileName = 'Attendance_Matrix_' + monthSheetName_(p.year, p.month) + '.xlsx';
  var file = exportSpreadsheet_(ss, [sh], fileName);
  var html = HtmlService.createHtmlOutput(
    '<p style="font-family:Arial;font-size:13px">Your file is ready:</p>' +
    '<p style="font-family:Arial;font-size:14px"><a href="' + file.getUrl() + '" target="_blank">' +
    fileName + '</a></p>' +
    '<p style="font-family:Arial;font-size:12px;color:#666">This is an exact copy of the Google Sheet tab, ' +
    'including colours, borders, merged headers and formulas.</p>'
  ).setWidth(460).setHeight(170);
  ui.showModalDialog(html, 'Download ready');
}

function downloadAllMonthMatrices() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), ui = SpreadsheetApp.getUi();
  var list = listMonthSheets_(ss);
  if (!list.length) { ui.alert('No month sheets found.'); return; }
  var sheets = list.map(function (x) {
    var ready = ensureMonthSheetReady_(x.sheet, x.year, x.month, { force: true });
    if (ready.overflow && ready.overflow.length) moveOverflowRows_(ss, ready.overflow);
    return x.sheet;
  });
  var file = exportSpreadsheet_(ss, sheets, 'Attendance_Matrix_All_Months.xlsx');
  var html = HtmlService.createHtmlOutput(
    '<p style="font-family:Arial;font-size:13px">All month tabs are in one workbook:</p>' +
    '<p style="font-family:Arial;font-size:14px"><a href="' + file.getUrl() + '" target="_blank">' +
    'Attendance_Matrix_All_Months.xlsx</a></p>'
  ).setWidth(460).setHeight(140);
  ui.showModalDialog(html, 'Download ready');
}

/* ------------------------- menu helpers / trigger ------------------------- */

function repairAllMonthSheets() { repairAllMonthSheets_(); }

function createNextMonthSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), ui = SpreadsheetApp.getUi();
  var list = listMonthSheets_(ss);
  if (!list.length) { ui.alert('No month sheet (like NOV26) found to copy the staff list from.'); return; }
  var latest = list[list.length - 1];
  var t = latest.year * 12 + latest.month;
  var y = Math.floor(t / 12), m = (t % 12) + 1;
  var name = monthSheetName_(y, m);
  if (ui.alert('Create ' + name + '?',
      'Copies the staff list from ' + latest.sheet.getName() + ' and marks Sundays in red.',
      ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var sh = createMonthSheet_(ss, y, m);
  ui.alert(sh.getName() + ' is ready.');
}

/** Runs daily from a trigger: makes sure the current month has its sheet. */
function ensureCurrentMonthSheet() {
  var ss = getSs_(), now = new Date();
  var y = now.getFullYear(), m = now.getMonth() + 1;
  if (findMonthSheet_(ss, y, m)) return;
  if (canAutoCreate_(ss, y, m)) createMonthSheet_(ss, y, m);
}

function installMonthTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'ensureCurrentMonthSheet') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('ensureCurrentMonthSheet').timeBased().everyDays(1).atHour(1).create();
  SpreadsheetApp.getUi().alert('Done. Every day at about 1 AM the script creates the new month sheet if it is missing.');
}
