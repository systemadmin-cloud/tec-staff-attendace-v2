/**
 * StaffSync.gs   (keep only ONE copy of this file in the project; delete any older StaffSync copy)
 * Web dashboard <-> Google Sheet.
 *  1) syncStaff(staff, secret)      adds staff sent from the dashboard to the month tabs.
 *  2) getMonthFromSheet(y, m, secret)  sends a WHOLE month in one call (the dashboard keeps it and then moves between days instantly).
 *     getDayFromSheet(date, secret) sends one day's In / Out / Late / L1 / L2 / Present / Absent / One entry
 *                                   for every staff row, read from the month tab (e.g. DEC26), to the dashboard.
 *  3) doGet / doPost router at the bottom: dashboard requests are answered here, everything else goes to
 *     doGetOld_ / doPostOld_ (the renamed functions of WebUpload.gs).
 *
 * - Staff are added only to month tabs from the CURRENT month onward (old months stay as they are).
 * - A staff code that is already in a tab is skipped, so running it twice is safe.
 * - The new row is a copy of the last staff row (same formulas, Sunday red blocks, borders);
 *   only the In / Out punch cells are cleared. Columns A-F get: S.No, Emp code, Name, Dept, Type, Staff details.
 *
 * After any change here: Deploy > Manage deployments > pencil > Version: New version > Deploy.
 * To test without the web page: run testDashboardRead() in the editor and read View > Logs.
 */

var TEC_SYNC = { FIRST_STAFF_ROW: 3, CODE_COL: 2, FIRST_DAY_COL: 7 };
var TEC_SYNC_MONTHS = ['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'];

// Called by the page inside Apps Script (google.script.run.syncStaff) and by doPost for the outside web app.
function syncStaff(staff, secret) {
  try {
    const expected = (typeof WEB !== 'undefined' && WEB && WEB.SECRET) ? WEB.SECRET : 'tec';
    if (String(secret) !== String(expected)) return { ok: false, error: 'Wrong secret' };
    if (!staff || !staff.length) return { ok: false, error: 'No staff received' };

    const ss = (typeof WEB !== 'undefined' && WEB && WEB.SHEET_ID)
      ? SpreadsheetApp.openById(WEB.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const sheets = staffSyncMonthSheets_(ss);
      if (!sheets.length) return { ok: false, error: 'No month tab (like DEC26) found from the current month onward' };
      const results = sheets.map(sh => staffSyncAddToSheet_(sh, staff));
      SpreadsheetApp.flush();
      return { ok: true, results: results };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function staffSyncNorm_(v) {
  const s = String(v === null || v === undefined ? '' : v).trim();
  if (s === '') return '';
  const n = Number(s);
  return isNaN(n) ? s.toUpperCase() : String(n);   // "016" and 16 are the same code
}

// "DEC26", "Dec 26", "DEC'26", "December 2026" -> {y:2026, m:12}; backups like "DEC26_old_16Dec_1130" -> null
function tecSyncParseTab_(name) {
  const c = String(name).toUpperCase().replace(/[^A-Z0-9]/g, '');
  const m = /^([A-Z]{3})[A-Z]*(\d{2}|\d{4})$/.exec(c);
  if (!m) return null;
  const mi = TEC_SYNC_MONTHS.indexOf(m[1]);
  if (mi < 0) return null;
  return { y: m[2].length === 2 ? 2000 + Number(m[2]) : Number(m[2]), m: mi + 1 };
}

function staffSyncMonthSheets_(ss) {
  const now = new Date();
  const nowIdx = now.getFullYear() * 12 + now.getMonth();
  return ss.getSheets().filter(sh => {
    const p = tecSyncParseTab_(sh.getName());
    return !!p && p.y * 12 + (p.m - 1) >= nowIdx;
  });
}

function staffSyncAddToSheet_(sh, staff) {
  const first = TEC_SYNC.FIRST_STAFF_ROW;
  const lastCol = sh.getLastColumn();
  const nRows = Math.max(sh.getLastRow() - first + 1, 1);
  const codes = sh.getRange(first, TEC_SYNC.CODE_COL, nRows, 1).getValues();

  const have = {};
  let lastStaffRow = first - 1;
  codes.forEach((r, i) => {
    const k = staffSyncNorm_(r[0]);
    if (k !== '') { have[k] = true; lastStaffRow = first + i; }
  });
  if (lastStaffRow < first) return { sheet: sh.getName(), added: [], existing: [], error: 'No staff rows found to copy from' };

  const added = [], existing = [];
  staff.forEach(s => {
    const key = staffSyncNorm_(s.code);
    if (key === '') return;
    if (have[key]) { existing.push(String(s.code)); return; }

    const prevSno = Number(sh.getRange(lastStaffRow, 1).getValue());
    sh.insertRowAfter(lastStaffRow);
    const newRow = lastStaffRow + 1;

    // copy formulas + formats (Sunday red, borders) from the staff row above, then clear the In / Out punches
    sh.getRange(lastStaffRow, 1, 1, lastCol).copyTo(sh.getRange(newRow, 1, 1, lastCol));
    const dayPart = sh.getRange(newRow, TEC_SYNC.FIRST_DAY_COL, 1, lastCol - TEC_SYNC.FIRST_DAY_COL + 1);
    const formulas = dayPart.getFormulas()[0];
    dayPart.setFormulas([formulas.map(f => f || '')]);

    const codeVal = isNaN(Number(s.code)) ? String(s.code).trim() : Number(s.code);
    sh.getRange(newRow, 1, 1, 6).setValues([[
      isNaN(prevSno) ? newRow - first + 1 : prevSno + 1,
      codeVal, s.name || '', s.dept || '', s.type || 'FULL TIME', s.designation || ''
    ]]);

    have[key] = true;
    lastStaffRow = newRow;
    added.push(String(s.code));
  });
  return { sheet: sh.getName(), added: added, existing: existing };
}


/* ================= Read one day for the dashboard ================= */

function getDayFromSheet(dateKey, secret) {
  try {
    const expected = (typeof WEB !== 'undefined' && WEB && WEB.SECRET) ? WEB.SECRET : 'tec';
    if (String(secret) !== String(expected)) return { ok: false, error: 'Wrong secret' };
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(dateKey));
    if (!m) return { ok: false, error: 'Bad date: ' + dateKey };
    const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
    const tabName = TEC_SYNC_MONTHS[mo - 1] + String(y).slice(2);          // DEC26

    const ss = (typeof WEB !== 'undefined' && WEB && WEB.SHEET_ID)
      ? SpreadsheetApp.openById(WEB.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheets().filter(x => { const p = tecSyncParseTab_(x.getName()); return p && p.y === y && p.m === mo; })[0];
    if (!sh) return { ok: true, found: false, sheet: tabName, rows: [] };

    const tz = ss.getSpreadsheetTimeZone();
    const lastCol = sh.getLastColumn();
    const row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const row2 = sh.getRange(2, 1, 1, lastCol).getDisplayValues()[0];

    // find the day block: row 1 holds the date in the first cell of each (merged) block
    let start = -1;
    const wantDash = ('0' + d).slice(-2) + '-' + ('0' + mo).slice(-2) + '-' + y;
    const wantKey = m[0];
    for (let c = TEC_SYNC.FIRST_DAY_COL - 1; c < lastCol; c++) {
      const v = row1[c];
      if (v === '' || v === null) continue;
      let k = '';
      if (Object.prototype.toString.call(v) === '[object Date]') k = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      else k = String(v).trim();
      if (k === wantKey || k.indexOf(wantDash) === 0) { start = c; break; }
    }
    if (start < 0) return { ok: true, found: false, sheet: tabName + ' (no column for ' + wantDash + ')', rows: [] };

    let end = lastCol;
    for (let c = start + 1; c < lastCol; c++) { if (row1[c] !== '' && row1[c] !== null) { end = c; break; } }
    const width = end - start;

    const keyOf = h => {
      const t = String(h).trim().toLowerCase();
      if (t === 'in') return 'in'; if (t === 'out') return 'out'; if (t === 'hrs worked') return 'hrs';
      if (t === 'late') return 'late'; if (t === 'l1') return 'l1'; if (t === 'l2') return 'l2';
      if (t === 'present') return 'present'; if (t === 'absent') return 'absent'; if (t === 'one entry') return 'one';
      return '';
    };
    const keys = [];
    for (let i = 0; i < width; i++) keys.push(keyOf(row2[start + i]));
    const special = keys.indexOf('l1') < 0;                                     // Sunday / holiday blocks have no L1 / L2

    const first = TEC_SYNC.FIRST_STAFF_ROW;
    const nRows = Math.max(sh.getLastRow() - first + 1, 0);
    if (!nRows) return { ok: true, found: true, sheet: tabName, special: special, rows: [] };
    const info = sh.getRange(first, 1, nRows, 6).getValues();
    const vals = sh.getRange(first, start + 1, nRows, width).getValues();
    const disp = sh.getRange(first, start + 1, nRows, width).getDisplayValues();

    const rows = [];
    for (let i = 0; i < nRows; i++) {
      const code = info[i][TEC_SYNC.CODE_COL - 1];
      if (String(code).trim() === '') continue;
      const r = { sno: info[i][0], code: String(code).trim(), name: String(info[i][2]).trim(), dept: String(info[i][3]).trim(),
                  type: String(info[i][4]).trim(), designation: String(info[i][5]).trim(),
                  in: '', out: '', hrs: '', late: false, l1: false, l2: false, present: false, absent: false, one: false };
      for (let j = 0; j < width; j++) {
        const k = keys[j];
        if (!k) continue;
        if (k === 'in' || k === 'out' || k === 'hrs') r[k] = String(disp[i][j]).trim();
        else r[k] = Number(vals[i][j]) === 1;
      }
      rows.push(r);
    }
    return { ok: true, found: true, sheet: tabName, special: special, rows: rows };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

/* ================= Read a WHOLE month for the dashboard (one call, cached by the page) ================= */

function getMonthFromSheet(yearIn, monthIn, secret) {
  try {
    const expected = (typeof WEB !== 'undefined' && WEB && WEB.SECRET) ? WEB.SECRET : 'tec';
    if (String(secret) !== String(expected)) return { ok: false, error: 'Wrong secret' };
    const y = Number(yearIn), mo = Number(monthIn);
    if (!(y >= 2000 && y < 2100 && mo >= 1 && mo <= 12)) return { ok: false, error: 'Bad month: ' + yearIn + '-' + monthIn };
    const label = TEC_SYNC_MONTHS[mo - 1] + String(y).slice(2);

    const ss = (typeof WEB !== 'undefined' && WEB && WEB.SHEET_ID)
      ? SpreadsheetApp.openById(WEB.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheets().filter(x => { const p = tecSyncParseTab_(x.getName()); return p && p.y === y && p.m === mo; })[0];
    if (!sh) return { ok: true, found: false, sheet: label, y: y, m: mo };

    const tz = ss.getSpreadsheetTimeZone();
    const first = TEC_SYNC.FIRST_STAFF_ROW, fdc = TEC_SYNC.FIRST_DAY_COL;
    const lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();

    // staff rows = rows with an employee code (the tab itself is ~1000 rows long)
    const codes = sh.getRange(first, TEC_SYNC.CODE_COL, Math.max(lastRow - first + 1, 1), 1).getValues();
    let n = 0;
    codes.forEach((r, i) => { if (String(r[0]).trim() !== '') n = i + 1; });
    if (!n) return { ok: true, found: true, sheet: sh.getName(), y: y, m: mo, staff: [], days: {} };

    const row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const row2 = sh.getRange(2, 1, 1, lastCol).getDisplayValues()[0];

    // day blocks by the DATE in row 1 (a block of another month, e.g. 31-10 inside NOV26, is ignored)
    const marks = [];
    for (let c = fdc - 1; c < lastCol; c++) {
      const v = row1[c];
      if (v === '' || v === null) continue;
      let d = null;
      if (Object.prototype.toString.call(v) === '[object Date]') {
        if (!isNaN(v.getTime())) { const q = Utilities.formatDate(v, tz, 'yyyy-MM-dd').split('-'); d = { y: +q[0], m: +q[1], d: +q[2] }; }
      } else {
        const q = /(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/.exec(String(v));
        if (q) d = { y: +q[3], m: +q[2], d: +q[1] };
      }
      marks.push({ c: c, date: d });
    }
    const blocks = [], seen = {};
    marks.forEach((mk, i) => {
      if (!mk.date || mk.date.y !== y || mk.date.m !== mo || seen[mk.date.d]) return;
      seen[mk.date.d] = true;
      blocks.push({ day: mk.date.d, c: mk.c, end: i + 1 < marks.length ? marks[i + 1].c : lastCol });
    });

    const width = lastCol - fdc + 1;
    const info = sh.getRange(first, 1, n, 6).getValues();
    const vals = sh.getRange(first, fdc, n, width).getValues();
    const disp = sh.getRange(first, fdc, n, width).getDisplayValues();

    const keyOf = h => {
      const t = String(h).trim().toLowerCase();
      return t === 'in' ? 'in' : t === 'out' ? 'out' : t === 'hrs worked' ? 'hrs' : t === 'late' ? 'late' : t === 'l1' ? 'l1' :
             t === 'l2' ? 'l2' : t === 'present' ? 'present' : t === 'absent' ? 'absent' : t === 'one entry' ? 'one' : '';
    };

    // staff list once: [sno, code, name, dept, type, designation]; blank-code rows are skipped, order kept
    const keep = [], staff = [];
    for (let i = 0; i < n; i++) {
      const code = String(info[i][1]).trim();
      if (code === '') continue;
      keep.push(i);
      staff.push([info[i][0], code, String(info[i][2]).trim(), String(info[i][3]).trim(), String(info[i][4]).trim(), String(info[i][5]).trim()]);
    }

    const days = {};
    blocks.forEach(b => {
      const idx = {};
      for (let j = 0; j < b.end - b.c; j++) { const k = keyOf(row2[b.c + j]); if (k && idx[k] === undefined) idx[k] = b.c - (fdc - 1) + j; }
      const special = idx.l1 === undefined;                       // Sunday / holiday blocks have no L1 / L2
      const txt = (i, k) => idx[k] === undefined ? '' : String(disp[i][idx[k]]).trim();
      const flag = (i, k) => idx[k] === undefined ? 0 : (Number(vals[i][idx[k]]) === 1 ? 1 : 0);
      const v = keep.map(i => [txt(i, 'in'), txt(i, 'out'), txt(i, 'hrs'),
                               flag(i, 'late'), flag(i, 'l1'), flag(i, 'l2'), flag(i, 'present'), flag(i, 'absent'), flag(i, 'one')]);
      days[b.day] = { special: special, v: v };
    });
    return { ok: true, found: true, sheet: sh.getName(), y: y, m: mo, staff: staff, days: days };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}


// One call for doPost: handles the dashboard actions, returns null for anything else (so the old upload code still runs).
function staffSyncHandlePost_(body) {
  if (!body || !body.action) return null;
  let out;
  if (body.action === 'syncStaff') out = syncStaff(body.staff, body.secret);
  else if (body.action === 'getDay') out = getDayFromSheet(body.date, body.secret);
  else return null;
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= Router (so WebUpload.gs does not need new lines inside it) =================
 * In WebUpload.gs rename the two existing functions:
 *      function doGet(    ->  function doGetOld_(
 *      function doPost(   ->  function doPostOld_(
 * (leave their code as it is). The functions below take over doGet / doPost: the dashboard requests are answered here,
 * everything else goes to the old code. If WebUpload.gs has no doPost, only rename doGet.
 * Then: Deploy > Manage deployments > pencil > Version: New version > Deploy  (Execute as: Me, Access: Anyone).
 */
function staffSyncJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Answers as JSON, or as JSONP when ?callback=name is given (the dashboard uses JSONP so the browser never blocks the reply).
function staffSyncReply_(obj, callback) {
  const json = JSON.stringify(obj);
  if (callback && /^[A-Za-z_$][A-Za-z0-9_$.]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'ping') return staffSyncReply_({ ok: true, pong: true, router: 'v2', month: true }, p.callback);
    if (p.action === 'getDay') return staffSyncReply_(getDayFromSheet(p.date, p.secret), p.callback);
    if (p.action === 'getMonth') return staffSyncReply_(getMonthFromSheet(p.y, p.m, p.secret), p.callback);
    if (typeof doGetOld_ === 'function') return doGetOld_(e);          // upload page of WebUpload.gs
    return staffSyncReply_({ ok: false, error: 'Unknown request (no doGetOld_ in the project)' }, p.callback);
  } catch (err) {
    return staffSyncReply_({ ok: false, error: String(err && err.message ? err.message : err) }, p.callback);
  }
}

function doPost(e) {
  try {
    let body = null;
    try { body = JSON.parse(e.postData.contents); } catch (err) { body = null; }
    // 1. dashboard actions
    if (body && (body.action === 'syncStaff' || body.action === 'getDay')) {
      const out = staffSyncHandlePost_(body);
      if (out) return out;
    }
    // 2. punch-file upload from attendance.html (no "action" field: { secret, dryRun, alogText } or { secret, dryRun, months })
    //    Calls the same functions the Apps Script upload page uses, so WebUpload.gs does not need renaming.
    if (body && body.alogText && typeof processAlog === 'function') {
      return staffSyncJson_(processAlog(body.alogText, body.secret, !!body.dryRun));
    }
    if (body && body.months && typeof processRows === 'function') {
      return staffSyncJson_(processRows(body.months, body.secret, !!body.dryRun));
    }
    // 3. anything else goes to the old upload code, if it was renamed to doPostOld_
    if (typeof doPostOld_ === 'function') return doPostOld_(e);
    const why = (body && (body.alogText || body.months))
      ? 'The upload function is missing from the Apps Script project: add WebUpload.gs (it contains processAlog and processRows).'
      : 'Unknown request';
    return staffSyncJson_({ ok: false, error: why });
  } catch (err) {
    return staffSyncJson_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}


/* ================= Self-test: run this from the Apps Script editor ================= */
function testDashboardRead() {
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const secret = (typeof WEB !== 'undefined' && WEB && WEB.SECRET) ? WEB.SECRET : 'tec';
  const out = getDayFromSheet(today, secret);
  Logger.log('Date: ' + today + '   ok: ' + out.ok + '   found: ' + out.found + '   tab: ' + out.sheet);
  if (!out.ok) { Logger.log('ERROR: ' + out.error); return; }
  Logger.log('Staff rows: ' + out.rows.length + (out.special ? '   (Sunday / holiday block)' : ''));
  const c = { present: 0, absent: 0, l1: 0, l2: 0, one: 0 };
  out.rows.forEach(r => { ['present', 'absent', 'l1', 'l2', 'one'].forEach(k => { if (r[k]) c[k]++; }); });
  Logger.log('Present ' + c.present + ', Absent ' + c.absent + ', Late 1 ' + c.l1 + ', Late 2 ' + c.l2 + ', One entry ' + c.one);
  Logger.log('doGetOld_ exists: ' + (typeof doGetOld_ === 'function') + '   doPostOld_ exists: ' + (typeof doPostOld_ === 'function'));
}


/* ================= Setup checker: run checkSetup() in the Apps Script editor, then View > Logs ================= */
function checkSetup() {
  const L = [];
  const ok = (c, good, bad) => L.push((c ? 'OK     ' : 'FIX    ') + (c ? good : bad));
  const src = f => { try { return String(f); } catch (e) { return ''; } };

  // 1. Which doGet / doPost is live in this project? (the last one loaded wins, silently)
  ok(typeof doGet === 'function' && src(doGet).indexOf('staffSyncReply_') !== -1,
     'doGet is the StaffSync router.',
     'doGet is NOT the router. WebUpload.gs still has "function doGet(". Rename it to "function doGetOld_(" and search the project for other "function doGet".');
  ok(typeof doPost === 'function' && src(doPost).indexOf('staffSyncHandlePost_') !== -1,
     'doPost is the StaffSync router.',
     'doPost is NOT the router. In WebUpload.gs rename "function doPost(" to "function doPostOld_(".');
  ok(typeof doGetOld_ === 'function', 'doGetOld_ found (old upload page still works).',
     'doGetOld_ missing. Fine if WebUpload.gs has no doGet; otherwise rename it as above.');
  ok(typeof doPostOld_ === 'function', 'doPostOld_ found (old upload still works).',
     'doPostOld_ missing. Fine if WebUpload.gs has no doPost; otherwise rename it as above.');

  try { if (typeof STAFF_SYNC !== 'undefined') L.push('FIX    An OLD StaffSync copy is still in the project (it declares STAFF_SYNC). Delete that file.'); } catch (e) {}

  // 2. Sheet access and the month tab
  try {
    const ss = (typeof WEB !== 'undefined' && WEB && WEB.SHEET_ID) ? SpreadsheetApp.openById(WEB.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
    L.push('OK     Spreadsheet: ' + ss.getName());
    const now = new Date();
    const tab = TEC_SYNC_MONTHS[now.getMonth()] + String(now.getFullYear()).slice(2);
    ok(ss.getSheets().some(x => { const p = tecSyncParseTab_(x.getName()); return p && p.y === now.getFullYear() && p.m === now.getMonth() + 1; }), 'Month tab for ' + tab + ' exists (any spelling: DEC26 / Dec 26).', 'No tab for ' + tab + ' found (menu Attendance > Create next month sheet).');
  } catch (err) {
    L.push('FIX    Cannot open the spreadsheet: ' + err.message + '  (standalone script? set WEB.SHEET_ID in WebUpload.gs)');
  }

  // 3. Is the DEPLOYED web app the new version? Calls its own /exec URL.
  let url = '';
  try { url = ScriptApp.getService().getUrl(); } catch (e) {}
  if (!url) {
    L.push('FIX    No web app deployment yet: Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).');
  } else {
    L.push('INFO   Web app URL (must be the one in the dashboard): ' + url);
    try {
      const r = UrlFetchApp.fetch(url + '?action=ping', { muteHttpExceptions: true, followRedirects: true });
      const body = r.getContentText();
      const good = body.indexOf('"router":"v2"') !== -1;
      ok(good, 'Deployed web app answers ping with router v2.',
         'Deployed web app answered HTTP ' + r.getResponseCode() + ' but not with the router: "' + body.slice(0, 80).replace(/\s+/g, ' ') +
         '". Deploy > Manage deployments > pencil > Version: New version > Deploy.');
    } catch (err) {
      L.push('INFO   Could not call the web app from the editor (' + err.message + '). Open ' + url + '?action=ping in a private window instead.');
    }
  }
  Logger.log('\n' + L.join('\n'));
  return L.join('\n');
}
