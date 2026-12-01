/**
 * WebUpload.gs - second file in the same Apps Script project as MergeAttendance.gs
 * (it re-uses the helpers from MergeAttendance.gs and MonthSheet.gs).
 *
 * The HTML page POSTs the first DutyOn / last DutyOff of every staff member per day.
 * This script writes them into the month sheet (NOV26, DEC26 ...) and only fills
 * In / Out cells that are still empty - nothing already listed is changed.
 *
 * Fixed:
 *  - The target month is repaired first, so an ALOG covering 1 Nov - 31 Dec cannot
 *    put 30/31 into the wrong tab. Each month gets exactly its own days.
 *  - Sundays are painted by the real calendar.
 *  - The month layout and the consolidated Late total are rebuilt consistently.
 */

var WEB = {
  // Must be the same text as in the HTML page's "Secret" box. CHANGE THIS.
  SECRET: 'tec',
  // Leave '' when the script was opened from the sheet (Extensions > Apps Script).
  // For a stand-alone script, paste the Sheet ID (the part between /d/ and /edit).
  SHEET_ID: ''
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Upload')
    .setTitle('Daily Attendance - upload ALOG');
}

/**
 * Called by the upload page (google.script.run). Takes the raw ALOG text,
 * converts it and fills the month sheet(s). Only empty In / Out cells are filled.
 */
function processAlog(text, secret, dryRun) {
  if (secret !== WEB.SECRET) return { ok: false, error: 'Wrong secret.' };
  return runUpload_(parseAlog_(text), !!dryRun);
}

/** Same as processAlog, for a page that already converted the data (e.g. from an .xlsx export). */
function processRows(months, secret, dryRun) {
  if (secret !== WEB.SECRET) return { ok: false, error: 'Wrong secret.' };
  return runUpload_(months || [], !!dryRun);
}

function doPost(e) {
  try {
    var p = JSON.parse(e.postData.contents);
    if (p.secret !== WEB.SECRET) return json_({ ok: false, error: 'Wrong secret.' });
    var months = p.alogText ? parseAlog_(p.alogText) : (p.months || []);
    return json_(runUpload_(months, !!p.dryRun));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function runUpload_(months, dry) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var ss = getSs_();
    if (!ss) return { ok: false, error: 'No spreadsheet. Set WEB.SHEET_ID or open the script from the sheet.' };
    if (!months.length) return { ok: false, error: 'No valid punch rows found in the file.' };
    var out = [];
    months.forEach(function (mo) {
      var target = findMonthSheet_(ss, mo.year, mo.month);
      var created = false, ready = { repaired: false, overflow: [] };
      if (!target) {
        if (!canAutoCreate_(ss, mo.year, mo.month)) {
          out.push({ year: mo.year, month: mo.month, error: 'Month sheet ' + monthSheetName_(mo.year, mo.month) +
                     ' not found (only a month newer than the latest sheet is created automatically)' });
          return;
        }
        if (dry) {
          out.push({ sheet: monthSheetName_(mo.year, mo.month), willCreate: true, filled: (mo.rows || []).length * 2,
                     kept: 0, unmatched: [], changes: [] });
          return;
        }
        target = createMonthSheet_(ss, mo.year, mo.month);
        created = true;
      }
      if (dry && !isSheetNormalized_(target, mo.year, mo.month)) {
        out.push({ sheet: target.getName(), error: 'This month needs repair before a preview. ' +
                   'Run Attendance > Repair all month sheets first.' });
        return;
      }

      var settled = { moved: 0, kept: 0, failed: [] };
      if (!dry) {
        ready = ensureMonthSheetReady_(target, mo.year, mo.month, { force: true });
        if (ready.overflow && ready.overflow.length) settled = moveOverflowRows_(ss, ready.overflow);
      }
      var r = applyPunches_(target, mo.rows || [], mo.year, mo.month, dry);
      if (!dry) {
        writeLog_(ss, { getName: function () { return 'ALOG upload'; } }, target, r);
        formatSundays_(target, mo.year, mo.month);
      }
      out.push({
        sheet: target.getName(), created: created, repaired: ready.repaired,
        overflow: (ready.overflow || []).length,
        overflowMoved: settled.moved, overflowFailed: settled.failed.length,
        filled: r.changes.length, kept: r.kept, unmatched: r.unmatched,
        changes: r.changes.slice(0, 200).map(function (c) {
          return { day: c.day, code: c.code, name: c.name, field: c.field, time: c.time, old: c.old };
        })
      });
    });
    return { ok: true, dryRun: dry, months: out };
  } catch (err) {
    return { ok: false, error: String(err) };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/**
 * ALOG text (tab separated: No, TMNo, EnNo, Name, GMNo, Mode, In/Out, Antipass, ProxyWork, DateTime)
 * -> per month, per staff, per day: first DutyOn and last DutyOff.
 */
function parseAlog_(text) {
  text = String(text || '').replace(/^\uFEFF/, '');
  var lines = text.split(/\r\n|\n|\r/);
  var perDay = {};                                   // "y-m|code|day" -> {in, out}
  lines.forEach(function (line) {
    if (!line.trim()) return;
    var p = line.indexOf('\t') !== -1 ? line.split('\t') : line.split(',');
    if (p.length < 10) return;
    var code = normCode_(p[2]);
    if (!code || code === '999') return;
    var mode = String(p[6]).trim();
    var m = String(p[9]).trim().match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/);
    if (!m || (mode !== 'DutyOn' && mode !== 'DutyOff')) return;
    var key = m[1] + '-' + Number(m[2]) + '|' + code + '|' + Number(m[3]);
    var mins = Number(m[4]) * 60 + Number(m[5]);
    var rec = perDay[key] || (perDay[key] = { in: null, out: null });
    if (mode === 'DutyOn')  { if (rec.in === null  || mins < rec.in)  rec.in = mins; }
    else                    { if (rec.out === null || mins > rec.out) rec.out = mins; }
  });

  var byMonth = {};
  Object.keys(perDay).forEach(function (k) {
    var parts = k.split('|'), ym = parts[0].split('-');
    var mk = parts[0];
    if (!byMonth[mk]) byMonth[mk] = { year: Number(ym[0]), month: Number(ym[1]), rows: [] };
    var r = perDay[k];
    byMonth[mk].rows.push({ code: parts[1], day: Number(parts[2]),
                            in: r.in === null ? '' : fmtClock_(r.in),
                            out: r.out === null ? '' : fmtClock_(r.out) });
  });
  return Object.keys(byMonth).sort(function (a, b) {
    var x = byMonth[a], y = byMonth[b];
    return (x.year * 12 + x.month) - (y.year * 12 + y.month);
  }).map(function (k) { return byMonth[k]; });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
