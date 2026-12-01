/**
 * MergeAttendance.gs - merge the HTML matrix / ALOG upload into the month sheet.
 *
 * Fixed in this version:
 *  - The target month is repaired before writing, so day 1 is always day 1 and
 *    the last day of the month is never pushed into the next month.
 *  - Consolidated Late can total Late + L1 + L2 (see MONTH_LAYOUT.LATE_TOTAL_MODE).
 *  - Sundays are always painted by the real calendar.
 *  - Added "Download this month (Excel)" which exports the actual Google Sheet tab.
 */

var CONFIG = {
  // 'FILL_BLANKS'            -> write only into empty In / Out cells (default)
  // 'EARLIEST_IN_LATEST_OUT' -> also replace a later In and an earlier Out
  MODE: 'FILL_BLANKS',

  FIRST_DAY_COL: 7,        // column G: A-F are staff details
  TIME_FORMAT: 'h:mm',
  LOG_SHEET: 'Merge_Log'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Attendance')
    .addItem('Merge matrix into month sheet', 'mergeLatestMatrix')
    .addItem('Preview only (no changes)', 'previewMerge')
    .addSeparator()
    .addItem('Repair all month sheets (dates / Sundays / Late total)', 'repairAllMonthSheets')
    .addItem('Create next month sheet', 'createNextMonthSheet')
    .addItem('Sundays red + fix dates (this sheet)', 'fixSundaysOnThisSheet')
    .addSeparator()
    .addItem('Download this month (Excel)', 'downloadMonthMatrix')
    .addItem('Download all months (Excel)', 'downloadAllMonthMatrices')
    .addSeparator()
    .addItem('Auto-create month every day (install)', 'installMonthTrigger')
    .addToUi();
}

function mergeLatestMatrix() { runMerge_(false); }
function previewMerge()      { runMerge_(true);  }

function runMerge_(dryRun) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var matrixSheets = findMatrixSheets_(ss);
  if (!matrixSheets.length) {
    ui.alert('No matrix sheet found',
      'Import Attendance_Matrix_*.xlsx first (File > Import > Insert new sheet(s)).\n' +
      'The matrix sheet must have "THANGAVELU ENGINEERING COLLEGE" in cell A1.',
      ui.ButtonSet.OK);
    return;
  }
  var src = matrixSheets[matrixSheets.length - 1];

  var ym = matrixMonth_(src);
  if (!ym) {
    ui.alert('Month not found',
      'Cell A2 of "' + src.getName() + '" must contain the month and year, e.g. "December 2026".',
      ui.ButtonSet.OK);
    return;
  }
  var target = findMonthSheet_(ss, ym.year, ym.month);
  var willCreate = false;
  if (!target) {
    if (canAutoCreate_(ss, ym.year, ym.month)) willCreate = true;
    else {
      ui.alert('Month sheet not found',
        'There is no sheet "' + monthSheetName_(ym.year, ym.month) + '" and it cannot be created automatically ' +
        '(only a month newer than the latest existing one is created).', ui.ButtonSet.OK);
      return;
    }
  }

  var tName = target ? target.getName() : monthSheetName_(ym.year, ym.month);
  var answer = ui.alert(dryRun ? 'Preview' : 'Merge',
    'Source matrix : ' + src.getName() + '\nMonth sheet   : ' + tName +
    (willCreate ? '  (will be created)' : '') +
    '\nMode          : ' + CONFIG.MODE + (dryRun ? '\n\nNothing will be written.' : '') + '\n\nContinue?',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;

  if (willCreate) {
    if (dryRun) {
      ui.alert('Preview', tName + ' does not exist yet. It would be created from the latest month and all times in the file would be filled.', ui.ButtonSet.OK);
      return;
    }
    target = createMonthSheet_(ss, ym.year, ym.month);
  }

  var ready = { repaired: false, overflow: [] };
  var settled = { moved: 0, kept: 0, failed: [] };

  if (dryRun) {
    if (!isSheetNormalized_(target, ym.year, ym.month)) {
      ui.alert('Preview needs repair',
        'The month sheet "' + target.getName() + '" still has old day columns.\n' +
        'Run Attendance > Repair all month sheets first, or use Merge (it repairs before writing).',
        ui.ButtonSet.OK);
      return;
    }
  } else {
    ready = ensureMonthSheetReady_(target, ym.year, ym.month, { force: true });
    if (ready.overflow && ready.overflow.length) settled = moveOverflowRows_(ss, ready.overflow);
  }

  var entries = entriesFromMatrix_(src, ym.year, ym.month);
  var result = applyPunches_(target, entries, ym.year, ym.month, dryRun);

  if (!dryRun) {
    writeLog_(ss, src, target, result);
    formatSundays_(target, ym.year, ym.month);
  }

  var msg = (dryRun ? 'Would fill ' : 'Filled ') + result.changes.length + ' cell(s).\n' +
            'Already listed (left unchanged): ' + result.kept + '\n';
  if (ready.repaired) msg += 'Month layout repaired before writing: ' + target.getName() + '\n';
  if (ready.overflow && ready.overflow.length) {
    msg += '\n' + ready.overflow.length + ' row(s) were outside this month: ' +
           settled.moved + ' moved to the correct month, ' + settled.kept + ' already present' +
           (settled.failed.length ? ', ' + settled.failed.length + ' saved in Repair_Overflow' : '') + '.\n';
  }
  if (result.unmatched.length) {
    msg += '\nCodes in the matrix with no row in ' + target.getName() + ':\n' + result.unmatched.join(', ') + '\n';
  }
  if (result.changes.length) {
    msg += '\nFirst changes:\n' + result.changes.slice(0, 15).map(function (c) {
      return 'Day ' + c.day + '  ' + c.code + ' ' + c.name + '  ' + c.field + ' = ' + c.time +
             (c.old ? '  (was ' + c.old + ')' : '');
    }).join('\n');
    if (result.changes.length > 15) msg += '\n... full list in ' + CONFIG.LOG_SHEET;
  }
  ui.alert(dryRun ? 'Preview result' : 'Merge complete', msg, ui.ButtonSet.OK);
}

/** "Daily Attendance ... November 2026" in A2 of the matrix -> {year, month}. */
function matrixMonth_(src) {
  var title = String(src.getRange(2, 1).getDisplayValue());
  var m = title.match(/(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})/i);
  if (m) return { year: Number(m[2]), month: MONTHS_.indexOf(m[1].toUpperCase()) + 1 };
  return parseMonthName_(src.getName());
}

/** Matrix sheet -> [{code, day, in, out}] using the matrix's own header layout. */
function entriesFromMatrix_(src, year, month) {
  var start = dataStartRow_(src);
  if (!start) throw new Error('Could not find the "S.NO" header row in ' + src.getName());
  var lay = getLayout_(src, daysInMonth_(year, month));
  if (!lay.blocks.length) throw new Error('No In / Out day columns found in ' + src.getName());
  var n = lastStaffRow_(src, start) - start + 1;
  if (n <= 0) return [];
  var first = CONFIG.FIRST_DAY_COL;
  var width = lay.blocks[lay.blocks.length - 1].end - first + 1;

  var codes = src.getRange(start, 2, n, 1).getValues();
  var data  = src.getRange(start, first, n, width).getDisplayValues();
  var out = [];
  for (var s = 0; s < n; s++) {
    var code = normCode_(codes[s][0]);
    if (!code) continue;
    lay.blocks.forEach(function (b) {
      var tin = parseClock_(data[s][b.inCol - first]);
      var tout = parseClock_(data[s][b.outCol - first]);
      if (tin !== null || tout !== null) out.push({ code: code, day: b.day, 'in': tin, out: tout });
    });
  }
  return out;
}

function toMin_(v) {
  if (typeof v === 'number') return v;
  return parseClock_(v);
}

/**
 * Core writer used by the matrix merge AND the web upload.
 * entries: [{code, day, in, out}] (minutes since midnight or "HH:MM")
 * Returns {changes, kept, unmatched}.
 */
function applyPunches_(target, entries, year, month, dryRun) {
  if (!isSheetNormalized_(target, year, month)) {
    if (dryRun) {
      throw new Error(target.getName() + ': the month layout needs repair before a preview. ' +
                      'Run Attendance > Repair all month sheets first.');
    }
    ensureMonthSheetReady_(target, year, month, { force: true });
  }

  var start = dataStartRow_(target);
  if (!start) throw new Error('No "S.NO" header row in ' + target.getName());
  var nDays = daysInMonth_(year, month);
  var lay = getLayout_(target, nDays);
  if (lay.blocks.length !== nDays) {
    throw new Error(target.getName() + ': found ' + lay.blocks.length + ' day columns, expected ' + nDays +
                    '. Nothing was written. Run Attendance > Repair all month sheets.');
  }
  var first = CONFIG.FIRST_DAY_COL;
  var n = lastStaffRow_(target, start) - start + 1;
  if (n <= 0) return { changes: [], kept: 0, unmatched: [] };
  var width = lay.blocks[lay.blocks.length - 1].end - first + 1;

  var codes = target.getRange(start, 2, n, 1).getValues();
  var names = target.getRange(start, 3, n, 1).getValues();
  var raw   = target.getRange(start, first, n, width).getValues();
  var show  = target.getRange(start, first, n, width).getDisplayValues();

  var rowByCode = {};
  for (var i = 0; i < n; i++) {
    var k = normCode_(codes[i][0]);
    if (k && !(k in rowByCode)) rowByCode[k] = i;
  }

  var changes = [], kept = 0, unmatched = [], seen = {};
  entries.forEach(function (e) {
    var code = normCode_(e.code);
    var t = rowByCode[code];
    if (t === undefined) { unmatched.push(code); return; }
    var b = lay.blocks[Number(e.day) - 1];
    if (!b) return;
    [['In', e['in'], b.inCol], ['Out', e.out, b.outCol]].forEach(function (p, f) {
      var newMin = toMin_(p[1]);
      if (newMin === null || newMin === undefined) return;
      var col = p[2], idx = col - first;
      var key = t + ':' + col;
      if (seen[key]) return;
      seen[key] = true;

      var rawVal = raw[t][idx];
      var isBlank = (rawVal === '' || rawVal === null || rawVal === 0);
      var oldMin = isBlank ? null : parseClock_(show[t][idx]);
      var write = isBlank;
      if (!isBlank && CONFIG.MODE === 'EARLIEST_IN_LATEST_OUT' && oldMin !== null) {
        write = (f === 0) ? newMin < oldMin : newMin > oldMin;
      }
      if (!write) { kept++; return; }
      changes.push({ row: start + t, col: col, day: b.day, code: code, name: names[t][0],
                     field: p[0], time: fmtClock_(newMin), old: oldMin === null ? '' : fmtClock_(oldMin),
                     minutes: newMin });
    });
  });

  if (!dryRun && changes.length) {
    var byCol = {};
    changes.forEach(function (c) { (byCol[c.col] = byCol[c.col] || []).push(c); });
    Object.keys(byCol).forEach(function (col) {
      var list = byCol[col].sort(function (a, b) { return a.row - b.row; });
      var i = 0;
      while (i < list.length) {
        var j = i;
        while (j + 1 < list.length && list[j + 1].row === list[j].row + 1) j++;
        var run = list.slice(i, j + 1);
        var rng = target.getRange(run[0].row, Number(col), run.length, 1);
        rng.setValues(run.map(function (c) { return [c.minutes / 1440]; }));
        rng.setNumberFormat(CONFIG.TIME_FORMAT);
        i = j + 1;
      }
    });
    SpreadsheetApp.flush();
  }

  return { changes: changes, kept: kept, unmatched: unique_(unmatched) };
}

/* ---------------------------- helpers ---------------------------- */

/** Sheets whose A1 holds the college title and A2 starts with "Daily Attendance". */
function findMatrixSheets_(ss) {
  return ss.getSheets().filter(function (sh) {
    if (sh.getLastRow() < 6 || sh.getLastColumn() < 12) return false;
    var a = sh.getRange(1, 1, 2, 1).getDisplayValues();
    return String(a[0][0]).toUpperCase().indexOf('THANGAVELU') !== -1 &&
           String(a[1][0]).toLowerCase().indexOf('daily attendance') !== -1;
  });
}

function clean_(s) { return String(s).replace(/[^A-Za-z0-9]/g, '').toUpperCase(); }

/** "00000072", "72", 72, "72.0" -> "72" */
function normCode_(v) {
  var s = String(v === null || v === undefined ? '' : v).trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? s : String(n);
}

/** "08:52", "8:52:10", "8:52 AM", "-" -> minutes since midnight, or null. */
function parseClock_(txt) {
  var s = String(txt === null || txt === undefined ? '' : txt).trim();
  var m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?$/);
  if (!m) return null;
  var h = Number(m[1]), mi = Number(m[2]);
  if (m[3]) {
    var pm = m[3].toLowerCase() === 'pm';
    if (pm && h < 12) h += 12;
    if (!pm && h === 12) h = 0;
  }
  var total = h * 60 + mi;
  return total === 0 ? null : total;                     // 0:00 means "no punch"
}

function fmtClock_(min) {
  var h = Math.floor(min / 60), m = min % 60;
  return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m;
}

function unique_(a) {
  var seen = {};
  return a.filter(function (x) { return seen[x] ? false : (seen[x] = true); });
}

/** Appends one block per run to the Merge_Log sheet so every change can be audited. */
function writeLog_(ss, src, target, result) {
  var log = ss.getSheetByName(CONFIG.LOG_SHEET) || ss.insertSheet(CONFIG.LOG_SHEET);
  if (log.getLastRow() === 0) {
    log.appendRow(['Run time', 'Source sheet', 'Month sheet', 'Day', 'Emp code', 'Name', 'Field', 'New time', 'Old time']);
    log.setFrozenRows(1);
  }
  var now = new Date();
  var rows = result.changes.map(function (c) {
    return [now, src.getName(), target.getName(), c.day, c.code, c.name, c.field, c.time, c.old];
  });
  if (!rows.length) rows = [[now, src.getName(), target.getName(), '', '', 'No new entries', '', '', '']];
  log.getRange(log.getLastRow() + 1, 1, rows.length, 9).setValues(rows);
}
