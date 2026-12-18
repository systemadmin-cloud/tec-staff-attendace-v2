
function renderMaster() {
  const q = document.getElementById('masterSearch').value.trim().toLowerCase();
  const tbody = document.getElementById('masterBody');
  tbody.innerHTML = '';
  staffMaster.forEach((s, idx) => {
    if (q && !(s.code.toLowerCase().includes(q) || s.name.toLowerCase().includes(q) || s.dept.toLowerCase().includes(q))) return;
    const tr = document.createElement('tr');
    tr.innerHTML =
      '<td contenteditable="true" data-idx="' + idx + '" data-field="code">' + s.code + '</td>' +
      '<td contenteditable="true" data-idx="' + idx + '" data-field="name" class="name-cell">' + s.name + '</td>' +
      '<td contenteditable="true" data-idx="' + idx + '" data-field="dept">' + s.dept + '</td>' +
      '<td contenteditable="true" data-idx="' + idx + '" data-field="type">' + s.type + '</td>' +
      '<td contenteditable="true" data-idx="' + idx + '" data-field="designation">' + s.designation + '</td>' +
      '<td class="master-actions"><button data-remove="' + idx + '">✕</button></td>';
    tbody.appendChild(tr);
  });

  tbody.querySelectorAll('td[contenteditable]').forEach(td => {
    td.addEventListener('blur', () => {
      const idx = Number(td.getAttribute('data-idx'));
      const field = td.getAttribute('data-field');
      staffMaster[idx][field] = td.textContent.trim();
      saveMaster();
      if (!document.getElementById('results').classList.contains('hidden')) renderReportTable();
      if (typeof renderDashboard === 'function') renderDashboard();
    });
  });
  tbody.querySelectorAll('button[data-remove]').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.getAttribute('data-remove'));
      staffMaster.splice(idx, 1);
      saveMaster();
      renderMaster();
    });
  });
}

document.getElementById('masterSearch').addEventListener('input', renderMaster);



document.getElementById('addStaffBtn').addEventListener('click', () => {
  populateDeptList();
  document.getElementById('addStaffForm').classList.remove('hidden');
  document.getElementById('newStaffCode').focus();
});

document.getElementById('cancelAddStaffBtn').addEventListener('click', () => {
  document.getElementById('addStaffForm').classList.add('hidden');
  ['newStaffCode','newStaffName','newStaffDept','newStaffDesignation'].forEach(id => document.getElementById(id).value = '');
});

document.getElementById('confirmAddStaffBtn').addEventListener('click', () => {
  const code = document.getElementById('newStaffCode').value.trim();
  const name = document.getElementById('newStaffName').value.trim();
  const dept = document.getElementById('newStaffDept').value.trim();
  const type = document.getElementById('newStaffType').value;
  const designation = document.getElementById('newStaffDesignation').value.trim();

  if (!code || !name) { alert('Emp code and name are required.'); return; }
  if (staffMaster.some(s => normalizeEnno(s.code) === normalizeEnno(code))) {
    alert('Emp code ' + code + ' already exists in the staff master.');
    return;
  }

  const insertAt = dept ? findDeptInsertIndex(dept) : staffMaster.length;
  staffMaster.splice(insertAt, 0, { code, name, dept, type, designation });
  saveMaster();
  renderMaster();
  if (typeof renderDashboard === 'function') renderDashboard();
  if (typeof syncStaffToSheet === 'function') syncStaffToSheet([{ code, name, dept, type, designation }]);

  ['newStaffCode','newStaffName','newStaffDept','newStaffDesignation'].forEach(id => document.getElementById(id).value = '');
  document.getElementById('addStaffForm').classList.add('hidden');
});

document.getElementById('exportMasterBtn').addEventListener('click', () => {
  const rows = [['Emp Code', 'Faculty / Staff Name', 'Dept', 'Type', 'Designation']];
  staffMaster.forEach(s => rows.push([s.code, s.name, s.dept, s.type, s.designation]));
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{wch:12},{wch:26},{wch:18},{wch:12},{wch:18}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Staff Master');
  XLSX.writeFile(wb, 'Staff_Master.xlsx');
});

document.getElementById('importMasterBtn').addEventListener('click', () => document.getElementById('masterFileInput').click());
document.getElementById('masterFileInput').addEventListener('change', e => {
  if (!e.target.files.length) return;
  const file = e.target.files[0];
  const reader = new FileReader();
  reader.onload = ev => {
    const wb = XLSX.read(ev.target.result, { type: 'array', cellDates: true });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });
    let added = 0;
    const existing = masterMap();
    json.forEach(row => {
      const code = row[1] !== undefined ? row[1] : row[0];
      const name = row[2] !== undefined ? row[2] : row[1];
      const dept = row[3];
      if (!code || !name || typeof code === 'string' && code.toLowerCase().includes('code')) return;
      const codeStr = String(code).trim();
      if (existing[codeStr]) return;
      staffMaster.push({ code: codeStr, name: String(name).trim(), dept: dept ? String(dept).trim() : '', type: row[4] ? String(row[4]).trim() : 'FULL TIME', designation: row[5] ? String(row[5]).trim() : '' });
      added++;
    });
    saveMaster();
    renderMaster();
    alert(added + ' new staff added from file (existing codes were skipped).');
  };
  reader.readAsArrayBuffer(file);
});

document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById('panel-' + btn.getAttribute('data-tab')).classList.add('active');
  });
});

renderMaster();

let allRecords = [];
let lastRawText = '';
let processed = [];

const dropzone = document.getElementById('dropzone');
const fileInput = document.getElementById('fileInput');
const statusLine = document.getElementById('statusLine');

dropzone.addEventListener('click', () => fileInput.click());
dropzone.addEventListener('dragover', e => { e.preventDefault(); dropzone.classList.add('drag'); });
dropzone.addEventListener('dragleave', () => dropzone.classList.remove('drag'));
dropzone.addEventListener('drop', e => {
  e.preventDefault();
  dropzone.classList.remove('drag');
  if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
});
fileInput.addEventListener('change', e => { if (e.target.files.length) handleFile(e.target.files[0]); });

function setStatus(msg, isErr) {
  statusLine.textContent = msg;
  statusLine.className = 'status-line' + (isErr ? ' err' : '');
}

function excelSerialToDate(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'number') {
    const utcDays = Math.floor(v - 25569);
    const utcValue = utcDays * 86400;
    const dateInfo = new Date(utcValue * 1000);
    const frac = v - Math.floor(v);
    const seconds = Math.round(frac * 86400);
    return new Date(dateInfo.getFullYear(), dateInfo.getMonth(), dateInfo.getDate(),
      Math.floor(seconds / 3600), Math.floor((seconds % 3600) / 60), seconds % 60);
  }
  const parsed = new Date(v);
  return isNaN(parsed) ? null : parsed;
}

function detectAndDecodeText(buf) {
  const bytes = new Uint8Array(buf);
  let encoding = 'utf-8';
  let offset = 0;
  if (bytes[0] === 0xFF && bytes[1] === 0xFE) { encoding = 'utf-16le'; offset = 2; }
  else if (bytes[0] === 0xFE && bytes[1] === 0xFF) { encoding = 'utf-16be'; offset = 2; }
  else if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) { encoding = 'utf-8'; offset = 3; }
  const decoder = new TextDecoder(encoding);
  return decoder.decode(bytes.slice(offset));
}


function parseTextDateTime(s) {
  // Expects "YYYY-MM-DD HH:MM:SS"
  const m = String(s).trim().match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2}):(\d{2})/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2])-1, Number(m[3]), Number(m[4]), Number(m[5]), Number(m[6]));
}

function rowsFromDelimitedText(text) {
  const lines = text.split(/\r\n|\n|\r/).filter(l => l.trim().length);
  let rows = lines.map(l => l.split('\t').length > 1 ? l.split('\t') : l.split(','));
  if (rows.length && typeof rows[0][0] === 'string' && rows[0][0].toLowerCase().trim() === 'no') {
    rows = rows.slice(1);
  }
  return rows;
}

function extractRecords(rawRows) {
  const records = [];
  rawRows.forEach(r => {
    const enno = r[2];
    const name = r[3];
    const inout = r[6];
    const dtRaw = r[9];
    if (enno === null || enno === undefined || String(enno).trim() === '') return;
    if (normalizeEnno(enno) === '999') return;
    if (!inout || dtRaw === null || dtRaw === undefined || String(dtRaw).trim() === '') return;
    const dt = (dtRaw instanceof Date) ? dtRaw : (typeof dtRaw === 'number' ? excelSerialToDate(dtRaw) : parseTextDateTime(dtRaw));
    if (!dt) return;
    records.push({ enno: normalizeEnno(enno), name: (name || '').toString().trim(), inout: String(inout).trim(), dt });
  });
  return records;
}

function handleFile(file) {
  lastRawText = '';
  setStatus('Reading ' + file.name + ' …');
  const ext = file.name.split('.').pop().toLowerCase();

  if (ext === 'txt' || ext === 'csv') {
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const text = detectAndDecodeText(e.target.result);
        lastRawText = text;
        const rawRows = rowsFromDelimitedText(text);
        const records = extractRecords(rawRows);
        if (!records.length) {
          setStatus('No valid attendance rows found — check the file matches the expected column layout.', true);
          return;
        }
        allRecords = records; persistRecords();
        setStatus('Loaded ' + records.length + ' punch records from ' + file.name + '.');
        buildReport();
      } catch (err) {
        setStatus('Could not read that file: ' + err.message, true);
      }
    };
    reader.readAsArrayBuffer(file);
    return;
  }

  const reader = new FileReader();
  reader.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array', cellDates: true });
      let rawRows = [];
      wb.SheetNames.forEach(name => {
        const sheet = wb.Sheets[name];
        const json = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });
        let startRow = 0;
        if (json.length && typeof json[0][0] === 'string' && json[0][0].toLowerCase().includes('no')) startRow = 1;
        for (let i = startRow; i < json.length; i++) rawRows.push(json[i]);
      });
      const records = extractRecords(rawRows);
      if (!records.length) {
        setStatus('No valid attendance rows found — check the file matches the expected column layout.', true);
        return;
      }
      allRecords = records; persistRecords();
      setStatus('Loaded ' + records.length + ' punch records from ' + file.name + '.');
      buildReport();
    } catch (err) {
      setStatus('Could not read that file: ' + err.message, true);
    }
  };
  reader.readAsArrayBuffer(file);
}


function buildReport() {
  const mm = masterMap();
  const groups = {};
  allRecords.forEach(rec => {
    const dk = dateKey(rec.dt);
    const key = rec.enno + '|' + dk;
    if (!groups[key]) groups[key] = { enno: rec.enno, name: rec.name, date: new Date(rec.dt.getFullYear(), rec.dt.getMonth(), rec.dt.getDate()), on: [], off: [] };
    if (rec.inout === 'DutyOn') groups[key].on.push(rec.dt);
    else if (rec.inout === 'DutyOff') groups[key].off.push(rec.dt);
  });

  processed = Object.values(groups).map(g => {
    const ons = g.on.sort((a,b) => a-b);
    const offs = g.off.sort((a,b) => a-b);
    const firstIn = ons[0] || null;
    const lastOut = offs[offs.length-1] || null;
    let hours = null, status = 'OK';
    if (firstIn && lastOut) {
      const diff = (lastOut - firstIn) / 3600000;
      if (diff < 0) status = 'Invalid order'; else hours = diff;
    } else if (firstIn && !lastOut) status = 'Missing DutyOff';
    else if (lastOut && !firstIn) status = 'Missing DutyOn';

    const master = mm[g.enno];
    return { ...g, firstIn, lastOut, hours, status,
      dept: master ? master.dept : '', designation: master ? master.designation : '',
      mapped: !!master };
  }).sort((a,b) => a.date - b.date || Number(a.enno) - Number(b.enno));

  renderSummary();
  renderReportTable();
  document.getElementById('results').classList.remove('hidden');
  populateMatrixMonths();
  if (typeof dashAfterLoad === 'function') dashAfterLoad();
}

function renderSummary() {
  const days = new Set(processed.map(p => dateKey(p.date))).size;
  const emps = new Set(processed.map(p => p.enno)).size;
  const okCount = processed.filter(p => p.status === 'OK').length;
  const unmapped = processed.filter(p => !p.mapped).length;
  const avgHours = processed.filter(p => p.hours !== null).reduce((s,p) => s + p.hours, 0) / (okCount || 1);

  const grid = document.getElementById('summaryGrid');
  grid.innerHTML = '';
  const metrics = [
    ['Employees', emps, false], ['Days covered', days, false],
    ['Employee-day records', processed.length, false],
    ['Clean records', okCount, false],
    ['Avg hours/day', avgHours.toFixed(2), false],
    ['Unmapped (no dept)', unmapped, unmapped > 0]
  ];
  metrics.forEach(([label, value, warn]) => {
    const div = document.createElement('div');
    div.className = 'metric' + (warn ? ' warn' : '');
    div.innerHTML = '<div class="label">' + label + '</div><div class="value">' + value + '</div>';
    grid.appendChild(div);
  });
}

function renderReportTable() {
  const mm = masterMap();
  processed.forEach(p => {
    const master = mm[p.enno];
    p.dept = master ? master.dept : '';
    p.designation = master ? master.designation : '';
    p.mapped = !!master;
  });

  const search = document.getElementById('searchBox').value.trim().toLowerCase();
  const filter = document.getElementById('issueFilter').value;
  const tbody = document.getElementById('tableBody');
  tbody.innerHTML = '';

  let shown = processed.filter(p => {
    if (search && !(p.enno.includes(search) || p.name.toLowerCase().includes(search) || p.dept.toLowerCase().includes(search))) return false;
    if (filter === 'ok' && p.status !== 'OK') return false;
    if (filter === 'issue' && p.status === 'OK') return false;
    if (filter === 'unmapped' && p.mapped) return false;
    return true;
  });

  document.getElementById('rowCountHint').textContent = 'Showing ' + shown.length + ' of ' + processed.length + ' records';

  const frag = document.createDocumentFragment();
  shown.slice(0, 1000).forEach(p => {
    const tr = document.createElement('tr');
    if (!p.mapped) tr.className = 'unmapped';
    const tagClass = p.status === 'OK' ? 'ok' : 'issue';
    tr.innerHTML =
      '<td>' + fmtDate(p.date) + '</td>' +
      '<td>' + p.enno + '</td>' +
      '<td class="name-cell">' + p.name + '</td>' +
      '<td class="name-cell">' + (p.dept || '—') + '</td>' +
      '<td class="name-cell">' + (p.designation || '—') + '</td>' +
      '<td>' + (p.firstIn ? fmtTime(p.firstIn) : '–') + '</td>' +
      '<td>' + (p.lastOut ? fmtTime(p.lastOut) : '–') + '</td>' +
      '<td>' + (p.hours !== null ? fmtHM(p.hours) : '–') + '</td>' +
      '<td><span class="tag ' + tagClass + '">' + p.status + '</span></td>';
    frag.appendChild(tr);
  });
  tbody.appendChild(frag);
}

document.getElementById('searchBox').addEventListener('input', renderReportTable);
document.getElementById('issueFilter').addEventListener('change', renderReportTable);

document.getElementById('downloadDetailBtn').addEventListener('click', () => {
  const rows = [['Date','EnNo / Employee Code','Employee Name','Dept','Designation','First DutyOn','Last DutyOff','Working Hours']];
  processed.forEach(p => {
    rows.push([
      p.date, p.enno, p.name, p.dept || '', p.designation || '',
      p.firstIn ? fmtTime(p.firstIn) : '-',
      p.lastOut ? fmtTime(p.lastOut) : '-',
      p.hours !== null ? fmtHM(p.hours) : '-'
    ]);
  });
  const ws = XLSX.utils.aoa_to_sheet(rows, { cellDates: true });
  ws['!cols'] = [{wch:14},{wch:16},{wch:26},{wch:18},{wch:18},{wch:14},{wch:14},{wch:14}];
  for (let i = 2; i <= rows.length; i++) {
    const ref = 'A' + i;
    if (ws[ref]) ws[ref].z = 'DD-MM-YYYY';
  }
  ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: {r:0,c:0}, e: {r: rows.length-1, c: 7} }) };
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Attendance Report');
  XLSX.writeFile(wb, 'Attendance_Report.xlsx');
});

/* ================= Monthly matrix (college format) ================= */

const MONTH_NAMES = ['January','February','March','April','May','June','July','August','September','October','November','December'];
let matrixEdits = {}; // "row-col" -> edited text, cleared on regenerate
let currentMatrixMonthKey = null;
let lastMatrixResult = null;

function monthKeyOf(d) { return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0'); }

function populateMatrixMonths() {
  const sel = document.getElementById('matrixMonthSelect');
  const keys = Array.from(new Set(processed.map(p => monthKeyOf(p.date)))).sort();
  sel.innerHTML = '';
  keys.forEach(k => {
    const [y, m] = k.split('-').map(Number);
    const opt = document.createElement('option');
    opt.value = k;
    opt.textContent = MONTH_NAMES[m-1] + ' ' + y;
    sel.appendChild(opt);
  });
  if (keys.length) sel.value = keys[keys.length-1];
}





/* === MATRIX CORE START (pure logic, no DOM) === */
const MX_DAY_HEADERS = ['In ','Out','HRS Worked','Late','L1','L2','Present','Absent','ONE ENTRY'];
const MX_SPECIAL_HEADERS = ['In ','Out','HRS Worked','Late','Present','Absent'];
const MX_CONS_HEADERS = ['Late','L1','L2','Absent','In ','Out'];
const MX_DAY_FIELDS = ['in','out','hrs','late','l1','l2','present','absent','one'];
const MX_SPECIAL_FIELDS = ['in','out','hrs','late','present','absent'];
const MX_L1_SPAN = 15;   // L1 = cutoff+1 .. cutoff+15 minutes, L2 = later

function mxPad(n) { return String(n).padStart(2, '0'); }

function mxCol(n) { // 1-based column number -> letters
  let s = '';
  while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function mxParseHM(s) {
  if (s === null || s === undefined || s === '') return null;
  const m = String(s).trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (!m) return null;
  const t = Number(m[1]) * 60 + Number(m[2]);
  return t === 0 ? null : t;                     // 0:00 = no punch, like the Google Sheet
}

// Fills hrs / late / l1 / l2 / present / absent / one from cell.in and cell.out (same rules as the sheet formulas).
function mxDerive(cell, special, cutoff) {
  const i = mxParseHM(cell.in), o = mxParseHM(cell.out);
  cell.hrs = cell.late = cell.l1 = cell.l2 = cell.present = cell.absent = cell.one = '';
  if (i !== null && o !== null && o > i) { const d = o - i; cell.hrs = Math.floor(d / 60) + ':' + mxPad(d % 60); }
  if (!special) {
    if (i === null) cell.absent = 1;
    else {
      cell.present = 1;
      if (i > cutoff) { cell.late = 1; if (i <= cutoff + MX_L1_SPAN) cell.l1 = 1; else cell.l2 = 1; }
      if (o === null) cell.one = 1;
    }
  }
  return cell;
}

function mxConsolidate(row) {
  const c = { late: 0, l1: 0, l2: 0, absent: 0, in: 0, out: 0 };
  row.dayCells.forEach(x => {
    if (x.late === 1) c.late++;
    if (x.l1 === 1) c.l1++;
    if (x.l2 === 1) c.l2++;
    if (x.absent === 1) c.absent++;
    if (mxParseHM(x.in) !== null) c.in++;
    if (mxParseHM(x.out) !== null) c.out++;
  });
  row.consolidated = c;
  return c;
}

// Column layout of a month: [{day, special, start (1-based), headers}], consStart, totalCols
function mxLayout(days) {
  let col = 7;
  const blocks = days.map(day => {
    const headers = day.isSpecial ? MX_SPECIAL_HEADERS : MX_DAY_HEADERS;
    const b = { day, special: day.isSpecial, start: col, headers };
    col += headers.length;
    return b;
  });
  return { blocks, consStart: col, totalCols: col + MX_CONS_HEADERS.length - 1 };
}

// Formula text (without "=") for columns 7..totalCols of excel row r; null = manual In / Out cell.
function mxRowFormulas(layout, r, cutoff) {
  const out = [], lates = [], l1s = [], l2s = [], abs = [], ins = [], outs = [];
  const L1E = cutoff + MX_L1_SPAN;
  layout.blocks.forEach(b => {
    const I = mxCol(b.start) + r, O = mxCol(b.start + 1) + r;
    const mi = 'ROUND(' + I + '*1440,0)', mo = 'ROUND(' + O + '*1440,0)';
    const hrs = 'IF(AND(' + mi + '>0,' + mo + '>0),' + O + '-' + I + ',"")';
    ins.push(I); outs.push(O);
    if (b.special) {
      out.push(null, null, hrs, null, null, null);
    } else {
      const AB = mxCol(b.start + 7) + r;
      out.push(null, null, hrs,
        'IF(' + mi + '>' + cutoff + ',1,"")',
        'IF(AND(' + mi + '>' + cutoff + ',' + mi + '<=' + L1E + '),1,"")',
        'IF(' + mi + '>' + L1E + ',1,"")',
        'IF(' + mi + '>0,1,"")',
        'IF(' + mi + '=0,1,"")',
        'IF(AND(OR(' + mi + '=0,' + mo + '=0),' + AB + '<>1),1,"")');
      lates.push(mxCol(b.start + 3) + r); l1s.push(mxCol(b.start + 4) + r);
      l2s.push(mxCol(b.start + 5) + r); abs.push(AB);
    }
  });
  out.push('SUM(' + lates.join(',') + ')', 'SUM(' + l1s.join(',') + ')', 'SUM(' + l2s.join(',') + ')',
           'SUM(' + abs.join(',') + ')', 'COUNT(' + ins.join(',') + ')', 'COUNT(' + outs.join(',') + ')');
  return out;
}

// Builds the full matrix data structure for one month.
function buildMatrixData(monthKey) {
  const [year, month] = monthKey.split('-').map(Number);
  const nDays = daysInMonth(year, month);
  const holidays = parseHolidaySet();
  const cutoffMin = parseCutoffMinutes();

  const byEnnoDate = {};
  processed.forEach(p => {
    if (monthKeyOf(p.date) !== monthKey) return;
    if (!byEnnoDate[p.enno]) byEnnoDate[p.enno] = {};
    byEnnoDate[p.enno][dateKey(p.date)] = p;
  });

  const days = [];
  for (let d = 1; d <= nDays; d++) {
    const date = new Date(year, month - 1, d);
    const isSunday = date.getDay() === 0;
    const label = fmtDate(date);
    const isHoliday = holidays.has(label);
    let headerText = label;
    if (isSunday) headerText += '(SUNDAY)';
    else if (isHoliday) headerText += '(HOLIDAY)';
    days.push({ date, dk: dateKey(date), label, headerText, isSunday, isHoliday, isSpecial: isSunday || isHoliday });
  }

  function computeRow(enno) {
    const dayCells = days.map(day => {
      const rec = byEnnoDate[enno] ? byEnnoDate[enno][day.dk] : null;
      const cell = { in: rec && rec.firstIn ? fmtTimeHM(rec.firstIn) : '', out: rec && rec.lastOut ? fmtTimeHM(rec.lastOut) : '' };
      return mxDerive(cell, day.isSpecial, cutoffMin);
    });
    const row = { dayCells };
    mxConsolidate(row);
    return row;
  }

  const masterEnnos = new Set(staffMaster.map(s => normalizeEnno(s.code)));
  const rows = staffMaster.map((s, idx) => {
    const r = computeRow(normalizeEnno(s.code));
    return { sno: idx + 1, code: s.code, name: s.name, dept: s.dept, type: s.type, designation: s.designation,
             dayCells: r.dayCells, consolidated: r.consolidated, unmapped: false };
  });

  const punchedEnnos = Array.from(new Set(
    processed.filter(p => monthKeyOf(p.date) === monthKey).map(p => p.enno)
  )).filter(enno => !masterEnnos.has(enno)).sort((a, b) => Number(a) - Number(b));

  punchedEnnos.forEach(enno => {
    const nameRec = processed.find(p => p.enno === enno && p.name);
    const r = computeRow(enno);
    rows.push({ sno: rows.length + 1, code: enno, name: nameRec ? nameRec.name : '(name not enrolled)',
                dept: '(not in staff master)', type: '', designation: '',
                dayCells: r.dayCells, consolidated: r.consolidated, unmapped: true });
  });

  return { year, month, days, rows, cutoffMin };
}
/* === MATRIX CORE END === */

function matrixCellKey(r, c) { return r + '-' + c; }

function mxFieldsFor(day) { return day.isSpecial ? MX_SPECIAL_FIELDS : MX_DAY_FIELDS; }

function renderMatrixTable(result) {
  lastMatrixResult = result;
  matrixEdits = {};
  const wrap = document.getElementById('matrixTableWrap');
  const table = document.createElement('table');
  const RED = '#ff0000', BLUE = '#8db3e2';

  const theadRow1 = document.createElement('tr');
  for (let i = 0; i < 6; i++) theadRow1.appendChild(document.createElement('th'));
  result.days.forEach(day => {
    const th = document.createElement('th');
    th.colSpan = mxFieldsFor(day).length;
    th.textContent = day.headerText;
    if (day.isSpecial) { th.style.background = RED; th.style.color = '#fff'; }
    theadRow1.appendChild(th);
  });
  const consolTh = document.createElement('th');
  consolTh.colSpan = MX_CONS_HEADERS.length;
  consolTh.textContent = 'Consolidated';
  consolTh.style.background = BLUE; consolTh.style.color = '#000';
  theadRow1.appendChild(consolTh);

  const theadRow2 = document.createElement('tr');
  ['S.No','Emp Code','Faculty Name','Dept','Type','Staff Details'].forEach(h => {
    const th = document.createElement('th'); th.textContent = h; theadRow2.appendChild(th);
  });
  result.days.forEach(day => {
    (day.isSpecial ? MX_SPECIAL_HEADERS : MX_DAY_HEADERS).forEach(h => {
      const th = document.createElement('th'); th.textContent = h.trim(); 
      if (day.isSpecial) { th.style.background = RED; th.style.color = '#fff'; }
      theadRow2.appendChild(th);
    });
  });
  MX_CONS_HEADERS.forEach(h => {
    const th = document.createElement('th'); th.textContent = h.trim();
    th.style.background = BLUE; th.style.color = '#000';
    theadRow2.appendChild(th);
  });

  const thead = document.createElement('thead');
  thead.appendChild(theadRow1);
  thead.appendChild(theadRow2);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  result.rows.forEach((row, rIdx) => {
    const tr = document.createElement('tr');
    if (row.unmapped) tr.className = 'unmapped';
    [row.sno, row.code, row.name, row.dept, row.type, row.designation].forEach((val, cIdx) => {
      const td = document.createElement('td');
      td.className = cIdx === 2 || cIdx === 3 || cIdx === 5 ? 'name-cell' : '';
      td.textContent = val;
      tr.appendChild(td);
    });
    row.dayCells.forEach((cell, dIdx) => {
      const day = result.days[dIdx];
      mxFieldsFor(day).forEach(field => {
        const td = document.createElement('td');
        const editable = field === 'in' || field === 'out';
        if (editable) td.contentEditable = 'true';
        td.textContent = cell[field] === '' || cell[field] === undefined ? '' : cell[field];
        td.setAttribute('data-r', rIdx);
        td.setAttribute('data-d', dIdx);
        td.setAttribute('data-f', field);
        if (day.isSpecial) { td.style.background = RED; td.style.color = '#fff'; }
        tr.appendChild(td);
      });
    });
    ['late','l1','l2','absent','in','out'].forEach(field => {
      const td = document.createElement('td');
      td.textContent = row.consolidated[field];
      td.style.fontWeight = '600';
      td.style.background = BLUE;
      td.setAttribute('data-r', rIdx);
      td.setAttribute('data-c', field);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);

  wrap.innerHTML = '';
  wrap.appendChild(table);

  // Edit In / Out -> recalculate that staff row (day cells + consolidated) like the sheet formulas do.
  table.querySelectorAll('td[contenteditable]').forEach(td => {
    td.addEventListener('blur', () => {
      const r = Number(td.getAttribute('data-r'));
      const d = Number(td.getAttribute('data-d'));
      const f = td.getAttribute('data-f');
      const row = lastMatrixResult.rows[r];
      row.dayCells[d][f] = td.textContent.trim();
      mxDerive(row.dayCells[d], lastMatrixResult.days[d].isSpecial, lastMatrixResult.cutoffMin);
      mxConsolidate(row);
      table.querySelectorAll('td[data-r="' + r + '"]').forEach(c => {
        if (c.hasAttribute('data-c')) c.textContent = row.consolidated[c.getAttribute('data-c')];
        else if (c.getAttribute('data-d') === String(d) && c !== td) {
          const v = row.dayCells[d][c.getAttribute('data-f')];
          c.textContent = v === '' || v === undefined ? '' : v;
        }
      });
    });
  });
}

document.getElementById('generateMatrixBtn').addEventListener('click', () => {
  const monthKey = document.getElementById('matrixMonthSelect').value;
  if (!monthKey) { alert('Load a punch file on the Attendance report tab first.'); return; }
  currentMatrixMonthKey = monthKey;
  const result = buildMatrixData(monthKey);
  renderMatrixTable(result);
  const unmappedCount = result.rows.filter(r => r.unmapped).length;
  const hint = document.getElementById('matrixStatusHint');
  hint.textContent = unmappedCount
    ? unmappedCount + ' employee code(s) punched this month but aren\'t in the staff master yet — shown at the bottom, highlighted, by code. Add them on the Staff master tab to fill in their name/department.'
    : 'Every employee code found in this month\'s punch data is in the staff master.';
});

/* ---------- Excel download: same layout / formulas / colours as the Google Sheet month tab ---------- */
function mxSheetName(result) {
  return 'Matrix_' + MONTH_NAMES[result.month - 1].slice(0, 3).toUpperCase() + String(result.year).slice(2);   // Matrix_NOV26
}

function mxAddSheet(wb, result) {
  const ws = wb.addWorksheet(mxSheetName(result));
  const layout = mxLayout(result.days);
  const cutoff = result.cutoffMin;
  const nStaff = result.rows.length;
  const lastRow = 2 + nStaff;
  const RED = 'FFFF0000', BLUE = 'FF8DB3E2', YELLOW = 'FFFFF2CC';
  const thin = { style: 'thin', color: { argb: 'FF000000' } };
  const border = { top: thin, left: thin, bottom: thin, right: thin };

  // row 1: dates + Consolidated, row 2: headers
  ['S.NO','EMP\nCODE','Faculty Name','Dept','FULL TIME\n/PART TIME','Staff Details'].forEach((h, i) => { ws.getCell(2, i + 1).value = h; });
  layout.blocks.forEach(b => {
    const dt = b.day.date;
    const c = ws.getCell(1, b.start);
    c.value = new Date(Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate()));
    c.numFmt = b.day.isSunday ? 'dd-mm-yyyy"(SUNDAY)"' : (b.day.isHoliday ? 'dd-mm-yyyy"(HOLIDAY)"' : 'dd-mm-yyyy');
    ws.mergeCells(1, b.start, 1, b.start + b.headers.length - 1);
    b.headers.forEach((h, i) => { ws.getCell(2, b.start + i).value = h; });
  });
  ws.getCell(1, layout.consStart).value = 'Consolidated';
  ws.mergeCells(1, layout.consStart, 1, layout.totalCols);
  MX_CONS_HEADERS.forEach((h, i) => { ws.getCell(2, layout.consStart + i).value = h; });

  // staff rows
  result.rows.forEach((row, idx) => {
    const r = 3 + idx;
    [row.sno, row.code, row.name, row.dept, row.type, row.designation].forEach((v, i) => { ws.getCell(r, i + 1).value = v; });
    const forms = mxRowFormulas(layout, r, cutoff);
    forms.forEach((f, i) => {
      const col = 7 + i;
      const cell = ws.getCell(r, col);
      if (f !== null) cell.value = { formula: f };
    });
    layout.blocks.forEach((b, bi) => {
      const dc = row.dayCells[bi];
      const iMin = mxParseHM(dc.in), oMin = mxParseHM(dc.out);
      if (iMin !== null) { const c = ws.getCell(r, b.start); c.value = iMin / 1440; }
      if (oMin !== null) { const c = ws.getCell(r, b.start + 1); c.value = oMin / 1440; }
    });
    if (row.unmapped) for (let c = 1; c <= 6; c++) ws.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: YELLOW } };
  });

  // number formats, fills, borders, alignment
  layout.blocks.forEach(b => {
    b.headers.forEach((h, i) => {
      const t = h.trim();
      const fmt = (t === 'In' || t === 'Out') ? 'h:mm' : (t === 'HRS Worked' ? 'hh:mm;;"-"' : (t === 'ONE ENTRY' ? '#,##0' : '0'));
      for (let r = 3; r <= lastRow; r++) ws.getCell(r, b.start + i).numFmt = fmt;
    });
    if (b.special) {
      for (let r = 1; r <= lastRow; r++)
        for (let c = b.start; c < b.start + b.headers.length; c++)
          ws.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED } };
    }
  });
  for (let r = 1; r <= lastRow; r++)
    for (let c = layout.consStart; c <= layout.totalCols; c++) {
      ws.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
      if (r >= 3) ws.getCell(r, c).numFmt = '0';
    }
  for (let r = 1; r <= lastRow; r++)
    for (let c = 1; c <= layout.totalCols; c++) {
      const cell = ws.getCell(r, c);
      cell.border = border;
      cell.alignment = { horizontal: (c === 3 && r >= 3) ? 'left' : 'center', vertical: 'middle', wrapText: r <= 2 };
      if (r <= 2) cell.font = { bold: true };
    }

  ws.getColumn(1).width = 6; ws.getColumn(2).width = 9; ws.getColumn(3).width = 24;
  ws.getColumn(4).width = 14; ws.getColumn(5).width = 11; ws.getColumn(6).width = 16;
  for (let c = 7; c <= layout.totalCols; c++) ws.getColumn(c).width = 8;
  ws.views = [{ state: 'frozen', xSplit: 3, ySplit: 2 }];
}

async function mxDownload(wb, filename) {
  if (typeof ExcelJS === 'undefined') { alert('The Excel library (ExcelJS) could not be loaded. Check the internet connection and reload the page.'); return; }
  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
}

document.getElementById('downloadMonthBtn').addEventListener('click', async () => {
  if (!lastMatrixResult) { alert('Generate the matrix first.'); return; }
  if (typeof ExcelJS === 'undefined') { alert('The Excel library (ExcelJS) could not be loaded. Check the internet connection and reload the page.'); return; }
  const wb = new ExcelJS.Workbook();
  mxAddSheet(wb, lastMatrixResult);
  await mxDownload(wb, 'Attendance_Matrix_' + currentMatrixMonthKey + '.xlsx');
});

document.getElementById('downloadAllMonthsBtn').addEventListener('click', async () => {
  const keys = Array.from(new Set(processed.map(p => monthKeyOf(p.date)))).sort();
  if (!keys.length) { alert('Load a punch file first.'); return; }
  if (typeof ExcelJS === 'undefined') { alert('The Excel library (ExcelJS) could not be loaded. Check the internet connection and reload the page.'); return; }
  const wb = new ExcelJS.Workbook();
  keys.forEach(k => {
    const result = (lastMatrixResult && k === currentMatrixMonthKey) ? lastMatrixResult : buildMatrixData(k);   // keeps your table edits
    mxAddSheet(wb, result);
  });
  await mxDownload(wb, 'Attendance_Matrix_All_Months.xlsx');
});

/* ================= Update Google Sheet ================= */
(function () {
  const inApps = (typeof google !== 'undefined') && google.script && google.script.run;
  const urlEl = document.getElementById('syncUrl');
  const secEl = document.getElementById('syncSecret');
  const stEl = document.getElementById('syncStatus');
  const detEl = document.getElementById('syncDetail');
  urlEl.style.display = 'none'; secEl.style.display = 'none';
  try {
    urlEl.value = SYNC_URL;
    secEl.value = SYNC_SECRET;
  } catch (e) {}

  function hm(d) { return d ? String(d.getHours()).padStart(2,'0') + ':' + String(d.getMinutes()).padStart(2,'0') : ''; }

  // used only when the loaded file was .xlsx (no raw ALOG text available)
  function buildMonths() {
    const byMonth = {};
    processed.forEach(p => {
      const k = p.date.getFullYear() + '-' + (p.date.getMonth() + 1);
      if (!byMonth[k]) byMonth[k] = { year: p.date.getFullYear(), month: p.date.getMonth() + 1, rows: [] };
      byMonth[k].rows.push({ code: p.enno, day: p.date.getDate(), in: hm(p.firstIn), out: hm(p.lastOut) });
    });
    return Object.values(byMonth);
  }

  function show(out, dry) {
    if (!out || !out.ok) { stEl.className = 'status-line err'; stEl.textContent = 'Failed: ' + (out ? out.error : 'no response'); return; }
    let total = 0, lines = [];
    out.months.forEach(m => {
      if (m.error) { lines.push(m.year + '-' + m.month + ': ' + m.error); return; }
      total += m.filled;
      lines.push(m.sheet + ': ' + (dry ? 'would fill ' : 'filled ') + m.filled + ', already listed ' + m.kept +
        (m.unmatched.length ? ', codes not in sheet: ' + m.unmatched.join(', ') : ''));
      m.changes.forEach(c => lines.push('  day ' + c.day + '  ' + c.code + ' ' + c.name + '  ' + c.field + ' ' + c.time));
    });
    stEl.className = 'status-line';
    stEl.textContent = (dry ? 'Preview: ' : 'Done: ') + total + (total === 1 ? ' new entry' : ' new entries') + (dry ? ' would be added.' : ' added to the sheet.');
    if (out.fileDates) {
      const ks = Object.keys(out.fileDates).sort().slice(-3);
      lines.push('Script received punches for: ' + ks.map(k => k + ' (' + out.fileDates[k] + ')').join(', '));
    }
    out.months.forEach(m => { if (m.missingDays && m.missingDays.length) lines.push(m.sheet + ': NO column in the sheet for day(s) ' + m.missingDays.join(', ') + ' - nothing written for them'); });
    detEl.textContent = lines.join('\n');
    if (!dry) verifyAfterSend(lines);
  }

  // Read the newest date of the file back from the sheet, so a silent failure is visible right here.
  function readMonth(y, m) {
    if (inApps) return new Promise((res, rej) => google.script.run.withSuccessHandler(res).withFailureHandler(e => rej(new Error(e.message))).getMonthFromSheet(y, m, secEl.value));
    return new Promise((res, rej) => {
      const cb = '__vcb_' + Date.now(), sc = document.createElement('script');
      const t = setTimeout(() => { delete window[cb]; sc.remove(); rej(new Error('no answer in 25 s')); }, 25000);
      window[cb] = d => { clearTimeout(t); delete window[cb]; sc.remove(); res(d); };
      sc.onerror = () => { clearTimeout(t); sc.remove(); rej(new Error('web app returned a page, not data')); };
      sc.src = urlEl.value.trim() + '?action=getMonth&y=' + y + '&m=' + m + '&secret=' + encodeURIComponent(secEl.value) + '&callback=' + cb + '&_=' + Date.now();
      document.head.appendChild(sc);
    });
  }
  function verifyAfterSend(lines) {
    if (!processed.length) return;
    const last = processed.reduce((a, b) => (b.date > a ? b.date : a), processed[0].date);
    const y = last.getFullYear(), m = last.getMonth() + 1, d = last.getDate();
    const inFile = processed.filter(p => p.date.getTime() === last.getTime() && p.firstIn).length;
    const label = String(d).padStart(2, '0') + '-' + String(m).padStart(2, '0') + '-' + y;
    lines.push('', 'Check: file has ' + inFile + ' staff with an In punch on ' + label + '. Reading the sheet back…');
    detEl.textContent = lines.join('\n');
    readMonth(y, m).then(out => {
      let msg;
      if (!out || !out.ok) msg = 'Sheet read-back failed: ' + (out && out.error ? out.error : 'no response');
      else if (!out.found) msg = 'Sheet has NO month tab for ' + String(m).padStart(2, '0') + '-' + y + ' (' + out.sheet + '). Create it (Attendance > Create next month sheet).';
      else if (!out.days[d]) msg = 'Tab ' + out.sheet + ' has NO column block for ' + label + ', so nothing could be written. Run Attendance > Repair all month sheets.';
      else {
        const n = out.days[d].v.filter(v => v[0] && v[0] !== '0:00').length;
        msg = 'Sheet ' + out.sheet + ' now has ' + n + ' In punches on ' + label + ' (file: ' + inFile + ').' +
              (n === 0 ? '  NOTHING was written for this date: the Apps Script (processAlog in WebUpload.gs) skipped it.' :
               n < inFile ? '  Some staff are missing: see "codes not in sheet" above (add them in the staff master / dashboard).' : '  OK.');
      }
      lines[lines.length - 1] = 'Check: ' + msg;
      detEl.textContent = lines.join('\n');
    }).catch(e => { lines[lines.length - 1] = 'Check failed: ' + e.message; detEl.textContent = lines.join('\n'); });
  }
  function fail(msg) { stEl.className = 'status-line err'; stEl.textContent = msg; }

  function send(dry) {
    if (!processed.length) { alert('Load a punch file on this tab first.'); return; }
    try {  } catch (e) {}
    stEl.className = 'status-line';
    stEl.textContent = dry ? 'Checking…' : 'Updating…';
    detEl.textContent = '';
    const secret = secEl.value;

    if (inApps) {
      const run = google.script.run
        .withSuccessHandler(out => show(out, dry))
        .withFailureHandler(err => fail('Failed: ' + err.message));
      if (lastRawText) run.processAlog(lastRawText, secret, dry);
      else run.processRows(buildMonths(), secret, dry);
      return;
    }

    const url = urlEl.value.trim();
    if (!url) { stEl.textContent = ''; alert('Paste the Apps Script web app URL (…/exec) first.'); return; }
    const body = lastRawText ? { secret, dryRun: dry, alogText: lastRawText } : { secret, dryRun: dry, months: buildMonths() };
    fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) })
      .then(r => r.json()).then(out => show(out, dry))
      .catch(err => fail('Could not reach the web app: ' + err.message));
  }
  document.getElementById('syncPreviewBtn').addEventListener('click', () => send(true));
  document.getElementById('syncSendBtn').addEventListener('click', () => send(false));
})();


/* ---------- punch records remembered in this browser ---------- */
const REC_KEY = 'attendance_records_v1';
function persistRecords() {
  try { localStorage.setItem(REC_KEY, JSON.stringify(allRecords.map(r => [r.enno, r.name, r.inout, r.dt.getTime()]))); } catch (e) {}
}
function restoreRecords() {
  try {
    const raw = localStorage.getItem(REC_KEY);
    if (!raw) return;
    const arr = JSON.parse(raw);
    if (!arr.length) return;
    allRecords = arr.map(a => ({ enno: a[0], name: a[1], inout: a[2], dt: new Date(a[3]) }));
    setStatus('Restored ' + allRecords.length + ' punch records saved in this browser.');
    buildReport();
  } catch (e) {}
}

/* ---------- late cut-off / holidays are remembered for the other pages ---------- */
(function () {
  const cut = document.getElementById('lateCutoff'), hol = document.getElementById('holidayInput');
  try {
    if (localStorage.getItem('attendance_cutoff')) cut.value = localStorage.getItem('attendance_cutoff');
    if (localStorage.getItem('attendance_holidays')) hol.value = localStorage.getItem('attendance_holidays');
  } catch (e) {}
  cut.addEventListener('change', () => { try { localStorage.setItem('attendance_cutoff', cut.value.trim()); } catch (e) {} });
  hol.addEventListener('change', () => { try { localStorage.setItem('attendance_holidays', hol.value.trim()); } catch (e) {} });
})();

/* ---------- gliding tab indicator ---------- */
(function () {
  const bar = document.querySelector('.tabs');
  if (!bar) return;
  const glide = document.createElement('span');
  glide.className = 'tab-glide';
  bar.appendChild(glide);
  const move = () => {
    const a = bar.querySelector('.tab-btn.active');
    if (!a) return;
    glide.style.width = a.offsetWidth + 'px';
    glide.style.transform = 'translateX(' + a.offsetLeft + 'px)';
  };
  bar.addEventListener('click', e => { if (e.target.closest('.tab-btn')) requestAnimationFrame(move); });
  window.addEventListener('resize', move);
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(move);
  move(); setTimeout(move, 150);
})();

restoreRecords();
