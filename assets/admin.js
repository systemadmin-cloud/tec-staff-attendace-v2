/* ================= Admin dashboard ================= */
const DASH = { dk: null, cat: 'all', status: 'all', rows: [], hasData: false, special: false };

function dashParseKey(dk) { const [y, m, d] = dk.split('-').map(Number); return new Date(y, m - 1, d); }
function dashShift(dk, n) { const d = dashParseKey(dk); d.setDate(d.getDate() + n); return dateKey(d); }
function dashCatOf(s) { return /NON/i.test(s.designation || '') ? 'non' : 'teach'; }

/* ---------- read a day from the Google Sheet ---------- */
DASH.sheet = {}; DASH.months = {};   // dk -> { state: 'loading' | 'ok' | 'err', data, error, at }

function sheetCall(action, payload) {
  const inApps = (typeof google !== 'undefined') && google.script && google.script.run;
  if (inApps) {
    return new Promise((res, rej) => {
      const run = google.script.run.withSuccessHandler(res).withFailureHandler(e => rej(new Error(e.message)));
      if (action === 'getDay') run.getDayFromSheet(payload.date, SYNC_SECRET);
      else if (action === 'getMonth') run.getMonthFromSheet(payload.y, payload.m, SYNC_SECRET);
      else if (action === 'ping') res({ ok: true, pong: true });
      else rej(new Error('Unknown action'));
    });
  }
  const parse = t => { try { return JSON.parse(t); } catch (e) { throw new Error(NOREACH); } };
  if (action === 'getDay' || action === 'getMonth' || action === 'ping') {
    const q = '?action=' + action + (payload && payload.date ? '&date=' + encodeURIComponent(payload.date) : '') + (action === 'getMonth' ? '&y=' + payload.y + '&m=' + payload.m : '') + '&secret=' + encodeURIComponent(SYNC_SECRET);
    return sheetJsonp(SYNC_URL + q);
  }
  return fetch(SYNC_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(Object.assign({ action: action, secret: SYNC_SECRET }, payload)) })
    .then(r => r.text()).then(parse, () => { throw new Error(NOREACH); });
}

const NOREACH = 'Fix: in Apps Script keep ONE StaffSync.gs, rename doGet/doPost in WebUpload.gs to doGetOld_/doPostOld_, run checkSetup() in the editor, then Deploy > Manage deployments > pencil > New version > Deploy (Execute as: Me, Access: Anyone). If you made a NEW deployment, click Change URL and paste its /exec URL.';

// JSONP: loads the web app reply through a <script> tag, so no CORS problem.
function sheetJsonp(url) {
  return new Promise((res, rej) => {
    const cb = '__sheetcb_' + Date.now() + '_' + Math.floor(Math.random() * 1e6);
    const sc = document.createElement('script');
    let done = false, timer;
    const clean = () => { done = true; try { delete window[cb]; } catch (e) { window[cb] = undefined; } clearTimeout(timer); sc.remove(); };
    window[cb] = d => { if (done) return; clean(); res(d); };
    const fail = why => { if (done) return; clean(); rej(new Error(why + ' ' + NOREACH)); };
    // onerror: Google sent a login page / error page (access is not "Anyone", wrong URL, or the script has an error)
    sc.onerror = () => fail('The web app returned a page instead of data (not signed-in access, wrong URL, or a script error).');
    // onload without callback: something answered, but not the dashboard router (old WebUpload doGet still live)
    sc.onload = () => setTimeout(() => fail('The web app answered, but not with the dashboard router (old doGet still live).'), 0);
    timer = setTimeout(() => fail('No answer within 25 seconds.'), 25000);
    sc.src = url + '&callback=' + cb + '&_=' + Date.now();
    document.head.appendChild(sc);
  });
}

/* ---------- whole month at a time: one fetch, then every day of that month is instant ---------- */
DASH.months = {};   // 'yyyy-mm' -> { state: 'loading' | 'ok', promise, data, at }
const TTL_CURRENT_MONTH = 3 * 60 * 1000;     // this month changes when ALOG files are uploaded
const TTL_OLD_MONTH = 30 * 60 * 1000;
const TTL_NOT_FOUND = 60 * 1000;

function dashFresh(ym, at, found) {
  if (!at) return false;
  const age = Date.now() - at.getTime();
  if (found === false) return age < TTL_NOT_FOUND;
  return age < (ym === dateKey(new Date()).slice(0, 7) ? TTL_CURRENT_MONTH : TTL_OLD_MONTH);
}

function dashEnsureMonth(ym, force) {
  const m = DASH.months[ym];
  if (m && !force) {
    if (m.state === 'loading') return m.promise;
    if (m.state === 'ok' && dashFresh(ym, m.at, m.data.found)) return Promise.resolve(m);
  }
  const rec = { state: 'loading' };
  rec.promise = sheetCall('getMonth', { y: Number(ym.slice(0, 4)), m: Number(ym.slice(5, 7)) }).then(out => {
    if (!out || !out.ok) throw new Error(out && out.error ? out.error : 'No response from the web app');
    rec.state = 'ok'; rec.data = out; rec.at = new Date();
    return rec;
  }, err => { if (DASH.months[ym] === rec) delete DASH.months[ym]; throw err; });
  DASH.months[ym] = rec;
  return rec.promise;
}

// one day out of the month payload, in the same shape dashFromSheet() already understands
function dashDayFromMonth(md, dk) {
  if (!md.found) return { ok: true, found: false, sheet: md.sheet, rows: [] };
  const day = md.days[Number(dk.slice(8, 10))];
  if (!day) return { ok: true, found: false, sheet: md.sheet + ' (no column for ' + dk.split('-').reverse().join('-') + ')', rows: [] };
  const rows = md.staff.map((s, i) => {
    const v = day.v[i];
    return { sno: s[0], code: s[1], name: s[2], dept: s[3], type: s[4], designation: s[5],
             in: v[0], out: v[1], hrs: v[2], late: v[3] === 1, l1: v[4] === 1, l2: v[5] === 1, present: v[6] === 1, absent: v[7] === 1, one: v[8] === 1 };
  });
  return { ok: true, found: true, sheet: md.sheet, special: !!day.special, rows: rows };
}

// old way (one call per day): used only if the web app has no getMonth yet (Apps Script not re-deployed)
function dashFetchDayOld(dk) {
  return sheetCall('getDay', { date: dk }).then(out => {
    if (!out || !out.ok) throw new Error(out && out.error ? out.error : 'No response from the web app');
    DASH.noMonth = true;
    DASH.sheet[dk] = { state: 'ok', data: out, at: new Date() };
  }).catch(err => {
    DASH.sheet[dk] = { state: 'err', error: String(err.message || err) };
  });
}

function dashFetchDay(dk, force) {
  const ym = dk.slice(0, 7);
  const cur = DASH.sheet[dk];
  if (cur && !force) {
    if (cur.state === 'loading') return;
    if (cur.state === 'ok' && (DASH.noMonth || dashFresh(ym, cur.at, cur.data.found))) return;
  }
  DASH.sheet[dk] = { state: 'loading' };
  const done = () => { if (DASH.dk === dk) renderDashboard(); };
  if (DASH.noMonth) { dashFetchDayOld(dk).then(done); return; }
  dashEnsureMonth(ym, force).then(m => {
    DASH.sheet[dk] = { state: 'ok', data: dashDayFromMonth(m.data, dk), at: m.at };
    if (DASH.dk === dk) dashPrefetchMonths(ym);
  }).catch(() => dashFetchDayOld(dk)).then(done);
}

function dashGo(dk, force) {
  DASH.dk = dk;
  dashFetchDay(dk, force);      // sets the 'loading' state first, so no wrong message flashes
  renderDashboard();
  const e = DASH.sheet[dk];
  if (e && e.state === 'ok' && !DASH.noMonth) dashPrefetchMonths(dk.slice(0, 7));
}

// Quietly load the previous month (and the next one, up to next month) so switching months is instant too.
function dashPrefetchMonths(ym) {
  if (DASH.noMonth) return;
  setTimeout(() => {
    const y = Number(ym.slice(0, 4)), mo = Number(ym.slice(5, 7));
    const key = (yy, mm) => yy + '-' + String(mm).padStart(2, '0');
    const prev = mo === 1 ? key(y - 1, 12) : key(y, mo - 1);
    const next = mo === 12 ? key(y + 1, 1) : key(y, mo + 1);
    const now = new Date(), limit = key(now.getFullYear(), now.getMonth() + 1);
    const nextLimit = now.getMonth() === 11 ? key(now.getFullYear() + 1, 1) : key(now.getFullYear(), now.getMonth() + 2);
    [prev, next].forEach(k => {
      if (k === next && k > nextLimit) return;
      if (!DASH.months[k]) dashEnsureMonth(k).catch(() => {});
    });
  }, 500);
}

// Loading overlay: small, transparent card on the same screen.
(function () {
  const dots = ['.', '..', '...'];
  let i = 0, t = null;
  window.dashLoader = function (on, dk) {
    const el = document.getElementById('dashLoader');
    if (!el) return;
    el.classList.toggle('on', !!on);
    document.getElementById('panel-dashboard').classList.toggle('is-loading', !!on);
    if (on) {
      const sub = document.getElementById('dlSub');
      if (sub && dk) sub.textContent = 'Loading ' + ['January','February','March','April','May','June','July','August','September','October','November','December'][Number(dk.slice(5, 7)) - 1] + ' ' + dk.slice(0, 4) + ' from Google Sheet';
      if (!t) t = setInterval(() => { const d = document.getElementById('dlDots'); if (d) d.textContent = dots[i++ % 3]; }, 350);
    } else if (t) { clearInterval(t); t = null; }
  };
})();

function dashFromSheet(dk, data) {
  const date = dashParseKey(dk);
  const special = !!data.special;
  const rows = data.rows.map((r, i) => {
    const tin = (r.in && r.in !== '0:00') ? r.in : '', tout = (r.out && r.out !== '0:00') ? r.out : '';
    return {
      sno: i + 1, code: r.code, name: r.name, dept: r.dept, cat: /NON/i.test(r.designation || '') ? 'non' : 'teach',
      tin, tout, hrs: r.hrs || '',
      present: special ? !!tin : !!r.present, absent: special ? false : !!r.absent,
      l1: !!r.l1, l2: !!r.l2, one: !!r.one, off: special && !tin && !tout
    };
  });
  const hasData = rows.some(r => r.tin || r.tout);     // no punches at all = file not uploaded for that day yet
  if (!hasData) rows.forEach(r => { r.present = r.absent = r.l1 = r.l2 = r.one = false; });
  return { rows, hasData, special, date, source: 'sheet', sheetName: data.sheet };
}

// What the dashboard shows for the chosen date: sheet first, punch file only as a backup.
function dashGetModel() {
  const e = DASH.sheet[DASH.dk];
  if (e && e.state === 'ok' && e.data.found) return dashFromSheet(DASH.dk, e.data);
  const base = dashEmpty(DASH.dk);
  const fileHasDay = base.hasData;
  if (!e || e.state === 'loading') { base.rows.forEach(r => { r.present = r.absent = r.l1 = r.l2 = r.one = false; }); base.hasData = false; base.source = 'loading'; return base; }
  if (e && e.state === 'err') { base.source = fileHasDay ? 'file' : 'none'; base.err = e.error; if (!fileHasDay) base.hasData = false; return base; }
  if (e && e.state === 'ok' && !e.data.found) { base.source = fileHasDay ? 'file' : 'none'; base.missing = e.data.sheet; return base; }
  base.source = fileHasDay ? 'file' : 'none';
  return base;
}

// Rows shown while the sheet is loading / unavailable: the staff list with no data.
function dashEmpty(dk) {
  const date = dashParseKey(dk);
  const special = date.getDay() === 0 || parseHolidaySet().has(fmtDate(date));
  const rows = staffMaster.map((s, i) => ({
    sno: i + 1, code: s.code, name: s.name, dept: s.dept, cat: dashCatOf(s),
    tin: '', tout: '', hrs: '', present: false, absent: false, l1: false, l2: false, one: false, off: false
  }));
  return { rows, hasData: false, special, date };
}

function dashTally(rows) {
  const t = { total: rows.length, present: 0, absent: 0, l1: 0, l2: 0, one: 0 };
  rows.forEach(r => { if (r.present) t.present++; if (r.absent) t.absent++; if (r.l1) t.l1++; if (r.l2) t.l2++; if (r.one) t.one++; });
  return t;
}

function dashMatch(r, status) {
  return status === 'all' || (status === 'present' && r.present) || (status === 'absent' && r.absent) ||
         (status === 'l1' && r.l1) || (status === 'l2' && r.l2) || (status === 'one' && r.one);
}

function dashVisibleRows() {
  const q = document.getElementById('dashSearch').value.trim().toLowerCase();
  const inCat = DASH.rows.filter(r => DASH.cat === 'all' || r.cat === DASH.cat);
  const searched = inCat.filter(r => !q || String(r.code).toLowerCase().includes(q) || r.name.toLowerCase().includes(q) || (r.dept || '').toLowerCase().includes(q));
  return { inCat, shown: searched.filter(r => dashMatch(r, DASH.status)) };
}

function renderDashboard() {
  const dateEl = document.getElementById('dashDate');
  if (!DASH.dk) DASH.dk = dateKey(new Date());
  dateEl.value = DASH.dk;
  const todayK = dateKey(new Date());
  document.getElementById('dashToday').classList.toggle('active', DASH.dk === todayK);
  document.getElementById('dashYesterday').classList.toggle('active', DASH.dk === dashShift(todayK, -1));

  if (!DASH.sheet[DASH.dk]) dashFetchDay(DASH.dk);
  const c = dashGetModel();
  dashLoader(c.source === 'loading', DASH.dk);
  DASH.rows = c.rows; DASH.hasData = c.hasData; DASH.special = c.special;

  const wd = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'][c.date.getDay()];
  document.getElementById('dashDateLabel').textContent = wd + ', ' + fmtDate(c.date);

  const info = document.getElementById('dashDataInfo');
  const ent = DASH.sheet[DASH.dk];
  if (c.source === 'sheet') {
    info.textContent = 'Source: Google Sheet, tab ' + c.sheetName + (ent && ent.at ? ' (read at ' + fmtTimeHM(ent.at) + ')' : '') + '. Late, Late 1, Late 2, One entry follow the sheet formulas.';
  } else if (c.source === 'file') {
    info.textContent = 'Source: the punch file loaded in this page (the sheet could not be read for this date).';
  } else {
    info.textContent = '';
  }

  const note = document.getElementById('dashNotice');
  const offName = c.date.getDay() === 0 ? 'Sunday' : 'Holiday';
  const box = (cls, html) => '<div class="dash-note' + (cls ? ' ' + cls : '') + '">' + html + '</div>';
  let html = '';
  if (c.source === 'loading') html = '';
  else {
    if (c.err) html += box('err', 'Could not read the Google Sheet: ' + esc(c.err) + '<br>Check <b>StaffSync.gs</b> is added, <b>doGet / doPost</b> in WebUpload.gs are renamed to <b>doGetOld_ / doPostOld_</b>, and the web app is deployed as a <b>New version</b> (access: Anyone). Then click <b>Refresh from sheet</b>.');
    else if (c.missing) html += box('err', 'The Google Sheet has nothing for this date (' + esc(c.missing) + '). Check the month tab and its date columns.');
    if (c.special) html += box('', offName + ' - no one is marked absent.' + (c.hasData ? ' Staff who punched are shown as present.' : ''));
    else if (!c.hasData && !c.err && !c.missing) html += box('err', 'No punches in the sheet for ' + esc(fmtDate(c.date)) + ' yet, so present / absent cannot be counted. Upload that day\'s ALOG file on the <a href="attendance.html">Attendance Report</a> page first, then click <b>Refresh from sheet</b>.');
    else if (!c.hasData && (c.err || c.missing) && c.source === 'none') html += '';
  }
  note.innerHTML = html;

  // category cards (always show full counts for the date)
  const cards = document.getElementById('dashCatCards');
  const groups = [['teach', 'Teaching staff'], ['non', 'Non-teaching staff']];
  cards.innerHTML = '';
  groups.forEach(([k, label]) => {
    const t = dashTally(c.rows.filter(r => r.cat === k));
    const div = document.createElement('div');
    div.className = 'cat-card' + (DASH.cat === k ? ' active' : '');
    const v = x => c.hasData ? x : '-';
    div.innerHTML = '<h3>' + label + '<span>' + t.total + ' staff</span></h3><div class="cat-stats">' +
      '<div class="p"><b>' + v(t.present) + '</b><small>Present</small></div>' +
      '<div class="a"><b>' + v(t.absent) + '</b><small>Absent</small></div>' +
      '<div class="l"><b>' + v(t.l1) + '</b><small>Late 1</small></div>' +
      '<div class="l"><b>' + v(t.l2) + '</b><small>Late 2</small></div>' +
      '<div><b>' + v(t.one) + '</b><small>One entry</small></div></div>';
    div.addEventListener('click', () => { DASH.cat = DASH.cat === k ? 'all' : k; renderDashboard(); });
    cards.appendChild(div);
  });

  const { inCat, shown } = dashVisibleRows();
  const tc = dashTally(inCat);
  document.querySelectorAll('#dashCatSeg button').forEach(b => b.classList.toggle('active', b.dataset.cat === DASH.cat));
  document.querySelectorAll('#dashStatusSeg button').forEach(b => {
    const st = b.dataset.status;
    b.classList.toggle('active', st === DASH.status);
    const n = st === 'all' ? tc.total : tc[st];
    b.querySelector('.n').textContent = (c.hasData || st === 'all') ? n : '-';
  });

  document.getElementById('dashRowHint').textContent = 'Showing ' + shown.length + ' of ' + inCat.length + ' staff';
  const tbody = document.getElementById('dashBody');
  const frag = document.createDocumentFragment();
  shown.forEach((r, i) => {
    const tr = document.createElement('tr');
    if (r.absent) tr.className = 'row-absent';
    if (r.unmapped) tr.classList.add('unmapped');
    tr.dataset.code = r.code; tr.classList.add('clickable'); tr.title = 'Click to see ' + r.name + ' history';
    let tags = '';
    if (r.off) tags = '<span class="tag off">Off day</span>';
    else if (!c.hasData) tags = '<span class="tag off">No data</span>';
    else {
      if (r.present) tags += '<span class="tag present">Present</span>';
      if (r.absent) tags += '<span class="tag absent">Absent</span>';
      if (r.l1) tags += '<span class="tag l1">Late 1</span>';
      if (r.l2) tags += '<span class="tag l2">Late 2</span>';
      if (r.one) tags += '<span class="tag one">One entry</span>';
    }
    tr.innerHTML = '<td>' + (i + 1) + '</td><td>' + esc(r.code) + '</td><td class="name-cell">' + esc(r.name) + '</td>' +
      '<td class="name-cell">' + esc(r.dept || '-') + '</td><td class="name-cell">' + (r.cat === 'non' ? 'Non-teaching' : r.cat === 'unknown' ? 'Not in master' : 'Teaching') + '</td>' +
      '<td>' + esc(r.tin || '-') + '</td><td>' + esc(r.tout || '-') + '</td><td>' + esc(r.hrs || '-') + '</td><td>' + tags + '</td>';
    frag.appendChild(tr);
  });
  tbody.innerHTML = '';
  tbody.appendChild(frag);
}

/* date controls */
document.getElementById('dashToday').addEventListener('click', () => dashGo(dateKey(new Date())));
document.getElementById('dashYesterday').addEventListener('click', () => dashGo(dashShift(dateKey(new Date()), -1)));
document.getElementById('dashPrev').addEventListener('click', () => dashGo(dashShift(DASH.dk || dateKey(new Date()), -1)));
document.getElementById('dashNext').addEventListener('click', () => dashGo(dashShift(DASH.dk || dateKey(new Date()), 1)));
document.getElementById('dashDate').addEventListener('change', e => { if (e.target.value) dashGo(e.target.value); });
document.getElementById('dashTestBtn').addEventListener('click', () => {
  const info = document.getElementById('dashDataInfo');
  info.textContent = 'Testing the Google Sheet web app…';
  sheetCall('ping', {}).then(o => {
    info.textContent = (o && o.pong) ? 'Connection OK: the web app answered' + (o.router ? ' (router ' + o.router + ')' : '') + '. Now click Refresh from sheet.' : 'The web app answered but not with the dashboard router: ' + JSON.stringify(o).slice(0, 120);
  }).catch(err => {
    info.innerHTML = 'Connection failed. ' + esc(err.message) +
      '<br>URL used: <code>' + esc(SYNC_URL) + '</code> &nbsp; <a href="' + esc(SYNC_URL) + '?action=ping" target="_blank" rel="noopener">open ?action=ping in a new tab</a>' +
      ' (it must show <code>{"ok":true,"pong":true,"router":"v2"}</code>) &nbsp; <a href="#" id="dashChangeUrl">Change URL</a>';
    const a = document.getElementById('dashChangeUrl');
    if (a) a.addEventListener('click', ev => {
      ev.preventDefault();
      const u = prompt('Paste the Apps Script web app URL (ends with /exec):', SYNC_URL);
      if (!u) return;
      if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/.test(u.trim())) { alert('That is not a web app /exec URL.'); return; }
      SYNC_URL = u.trim();
      try { localStorage.setItem('attendance_sync_url', SYNC_URL); } catch (e) {}
      document.getElementById('dashTestBtn').click();
    });
  });
});
document.getElementById('dashRefreshBtn').addEventListener('click', () => { DASH.sheet = {}; DASH.months = {}; dashGo(DASH.dk || dateKey(new Date()), true); });
document.getElementById('dashSearch').addEventListener('input', renderDashboard);
document.querySelectorAll('#dashCatSeg button').forEach(b => b.addEventListener('click', () => { DASH.cat = b.dataset.cat; renderDashboard(); }));
document.querySelectorAll('#dashStatusSeg button').forEach(b => b.addEventListener('click', () => { DASH.status = b.dataset.status; renderDashboard(); }));

document.getElementById('dashExportBtn').addEventListener('click', () => {
  const { shown } = dashVisibleRows();
  if (!shown.length) { alert('Nothing to download for this view.'); return; }
  const statusOf = r => !DASH.hasData ? 'No data' : r.off ? 'Off day' :
    [r.present && 'Present', r.absent && 'Absent', r.l1 && 'Late 1', r.l2 && 'Late 2', r.one && 'One entry'].filter(Boolean).join(', ');
  const rows = [['S.No', 'Emp Code', 'Staff Name', 'Dept', 'Category', 'In', 'Out', 'Hours', 'Status']];
  shown.forEach((r, i) => rows.push([i + 1, r.code, r.name, r.dept, r.cat === 'non' ? 'Non-teaching' : r.cat === 'unknown' ? 'Not in master' : 'Teaching', r.tin, r.tout, r.hrs, statusOf(r)]));
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{wch:6},{wch:10},{wch:26},{wch:18},{wch:14},{wch:8},{wch:8},{wch:8},{wch:24}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, fmtDate(dashParseKey(DASH.dk)));
  XLSX.writeFile(wb, 'Daily_Attendance_' + DASH.dk + '_' + DASH.cat + '_' + DASH.status + '.xlsx');
});

/* ---------- Staff added in the dashboard -> staff master -> Google Sheet ---------- */
function dashSyncCfg() { return { url: SYNC_URL, secret: SYNC_SECRET }; }

function showStaffSync(out, count) {
  const st = document.getElementById('dashSyncStatus'), det = document.getElementById('dashSyncDetail');
  if (!out || !out.ok) { st.className = 'status-line err'; st.textContent = 'Sheet update failed: ' + (out && out.error ? out.error : 'no response'); det.textContent = ''; return; }
  let added = 0; const lines = [];
  out.results.forEach(r => {
    added += r.added.length;
    lines.push(r.sheet + ': ' + (r.added.length ? 'added ' + r.added.join(', ') : 'nothing new') + (r.existing.length ? ' (already there: ' + r.existing.length + ')' : ''));
  });
  st.className = 'status-line';
  st.textContent = added ? 'Sent to Google Sheet: ' + added + ' new staff row(s) added.' : 'Google Sheet already has these staff - nothing new to add.';
  det.textContent = lines.join('\n');
  DASH.sheet = {}; DASH.months = {}; dashGo(DASH.dk || dateKey(new Date()), true);   // show the new staff straight from the sheet
}

function syncStaffToSheet(list) {
  const st = document.getElementById('dashSyncStatus'), det = document.getElementById('dashSyncDetail');
  if (!list || !list.length) return;
  const cfg = dashSyncCfg();
  const inApps = (typeof google !== 'undefined') && google.script && google.script.run;
  det.textContent = '';
  if (inApps) {
    st.className = 'status-line'; st.textContent = 'Sending staff to the Google Sheet…';
    google.script.run.withSuccessHandler(out => showStaffSync(out)).withFailureHandler(err => showStaffSync({ ok: false, error: err.message })).syncStaff(list, cfg.secret);
    return;
  }
  if (!cfg.url) {
    st.className = 'status-line err';
    st.textContent = 'Saved in the dashboard, but no Google Sheet web app URL is set in the code.';
    return;
  }
  st.className = 'status-line'; st.textContent = 'Sending staff to the Google Sheet…';
  fetch(cfg.url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'syncStaff', secret: cfg.secret, staff: list }) })
    .then(r => r.json()).then(out => showStaffSync(out))
    .catch(err => showStaffSync({ ok: false, error: 'Could not reach the web app: ' + err.message }));
}

document.getElementById('dashAddStaffBtn').addEventListener('click', () => {
  const g = id => document.getElementById(id);
  const code = g('dashNewCode').value.trim(), name = g('dashNewName').value.trim(), dept = g('dashNewDept').value.trim();
  const designation = g('dashNewCat').value, type = g('dashNewType').value;
  if (!code || !name) { alert('Emp code and staff name are required.'); return; }
  if (!dept) { alert('Please enter the department.'); return; }
  if (staffMaster.some(s => normalizeEnno(s.code) === normalizeEnno(code))) { alert('Emp code ' + code + ' already exists in the staff master.'); return; }
  const insertAt = findDeptInsertIndex(dept);
  const staff = { code, name, dept, type, designation };
  staffMaster.splice(insertAt, 0, staff);
  saveMaster(); populateDeptList(); renderDashboard();
  ['dashNewCode', 'dashNewName', 'dashNewDept'].forEach(id => g(id).value = '');
  syncStaffToSheet([staff]);
});
document.getElementById('dashAddStaffBtn').addEventListener('focus', populateDeptList);
document.getElementById('dashNewDept').addEventListener('focus', populateDeptList);
document.getElementById('dashSyncAllBtn').addEventListener('click', () => syncStaffToSheet(staffMaster.map(s => ({ code: s.code, name: s.name, dept: s.dept, type: s.type, designation: s.designation }))));

populateDeptList();
renderDashboard();
dashGo(dateKey(new Date()));

/* ================= Staff history (click a staff row) ================= */
const HIST = { code: null, name: '', dept: '', months: [], sel: null, cache: {} };   // cache: ym -> summary

function histNorm(c) { const t = String(c == null ? '' : c).trim(); const n = Number(t); return t !== '' && !isNaN(n) ? String(n) : t.toUpperCase(); }
function histYmList(count) {           // newest first, ending with the current month
  const out = [], now = new Date();
  for (let i = 0; i < count; i++) { const d = new Date(now.getFullYear(), now.getMonth() - i, 1); out.push(d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0')); }
  return out;
}
const HIST_MON = ['January','February','March','April','May','June','July','August','September','October','November','December'];
function histMonthLabel(ym) { return HIST_MON[Number(ym.slice(5, 7)) - 1] + ' ' + ym.slice(0, 4); }

// One staff member out of one month payload: counts + every day.
function histSummarise(md, code) {
  if (!md || !md.found) return { found: false };
  const idx = md.staff.findIndex(s => histNorm(s[1]) === histNorm(code));
  if (idx < 0) return { found: true, inSheet: false };
  const ym = md.y + '-' + String(md.m).padStart(2, '0');
  const t = { present: 0, absent: 0, l1: 0, l2: 0, one: 0 }, days = [];
  Object.keys(md.days).map(Number).sort((a, b) => a - b).forEach(d => {
    const day = md.days[d], v = day.v[idx];
    const clean = x => (x && x !== '0:00') ? x : '';
    const tin = clean(v[0]), tout = clean(v[1]);
    const dayHasData = day.v.some(q => clean(q[0]) || clean(q[1]));   // nobody punched = ALOG not uploaded yet
    const date = new Date(md.y, md.m - 1, d);
    const row = { d: d, date: date, tin: tin, tout: tout, hrs: v[2] || '', special: !!day.special, st: [] };
    if (day.special) { row.off = true; if (tin) row.st.push('present'); }
    else if (!dayHasData) { row.nodata = true; }
    else {
      if (v[6] === 1) { t.present++; row.st.push('present'); }
      if (v[7] === 1) { t.absent++; row.st.push('absent'); }
      if (v[4] === 1) { t.l1++; row.st.push('l1'); }
      if (v[5] === 1) { t.l2++; row.st.push('l2'); }
      if (v[8] === 1) { t.one++; row.st.push('one'); }
    }
    days.push(row);
  });
  const counted = days.filter(r => !r.off && !r.nodata).length;
  return { found: true, inSheet: true, ym: ym, t: t, days: days, counted: counted };
}

function histOpen(code) {
  const row = DASH.rows.find(r => histNorm(r.code) === histNorm(code));
  HIST.code = code; HIST.name = row ? row.name : ''; HIST.dept = row ? row.dept : '';
  HIST.months = histYmList(6); HIST.cache = {};
  HIST.sel = (DASH.dk || dateKey(new Date())).slice(0, 7);
  if (HIST.months.indexOf(HIST.sel) < 0) HIST.months.unshift(HIST.sel);
  document.getElementById('histModal').classList.add('open');
  document.body.classList.add('modal-open');
  histRender();
  HIST.months.forEach(ym => {
    dashEnsureMonth(ym).then(m => { HIST.cache[ym] = histSummarise(m.data, code); })
      .catch(err => { HIST.cache[ym] = { error: String(err.message || err) }; })
      .then(() => { if (HIST.code === code) histRender(); });
  });
}
function histClose() { HIST.code = null; document.getElementById('histModal').classList.remove('open'); document.body.classList.remove('modal-open'); }

function histRender() {
  const q = id => document.getElementById(id);
  q('histTitle').textContent = HIST.name + '  (' + HIST.code + ')';
  q('histSub').textContent = HIST.dept || '';

  // month-wise table + cumulative total
  const tot = { present: 0, absent: 0, l1: 0, l2: 0 }; let rows = '';
  HIST.months.forEach(ym => {
    const c = HIST.cache[ym];
    let cells;
    if (!c) cells = '<td colspan="5" class="muted">Loading…</td>';
    else if (c.error) cells = '<td colspan="5" class="muted">Could not load</td>';
    else if (!c.found) cells = '<td colspan="5" class="muted">No sheet for this month</td>';
    else if (!c.inSheet) cells = '<td colspan="5" class="muted">Not in this month\'s sheet</td>';
    else {
      tot.present += c.t.present; tot.absent += c.t.absent; tot.l1 += c.t.l1; tot.l2 += c.t.l2;
      cells = '<td class="n p">' + c.t.present + '</td><td class="n a">' + c.t.absent + '</td><td class="n l">' + c.t.l1 + '</td><td class="n l">' + c.t.l2 + '</td><td class="n">' + (c.t.l1 + c.t.l2) + '</td>';
    }
    rows += '<tr class="hm' + (ym === HIST.sel ? ' sel' : '') + '" data-ym="' + ym + '"><td>' + histMonthLabel(ym) + '</td>' + cells + '</tr>';
  });
  q('histMonths').innerHTML = rows +
    '<tr class="tot"><td>Total (all months above)</td><td class="n p">' + tot.present + '</td><td class="n a">' + tot.absent + '</td><td class="n l">' + tot.l1 + '</td><td class="n l">' + tot.l2 + '</td><td class="n">' + (tot.l1 + tot.l2) + '</td></tr>';

  // chosen month: big numbers + day by day
  const c = HIST.cache[HIST.sel], box = q('histDetail');
  q('histSelLabel').textContent = histMonthLabel(HIST.sel);
  if (!c) { box.innerHTML = '<p class="hint">Loading ' + histMonthLabel(HIST.sel) + '…</p>'; return; }
  if (c.error) { box.innerHTML = '<p class="hint">Could not read this month: ' + esc(c.error) + '</p>'; return; }
  if (!c.found || !c.inSheet) { box.innerHTML = '<p class="hint">' + (c.found ? 'This staff is not in that month\'s sheet.' : 'There is no sheet tab for this month.') + '</p>'; return; }
  const t = c.t;
  let h = '<div class="hist-cards">' +
    '<div class="p"><b>' + t.present + '</b><small>Present</small></div>' +
    '<div class="a"><b>' + t.absent + '</b><small>Absent</small></div>' +
    '<div class="l"><b>' + t.l1 + '</b><small>Late 1 (L1)</small></div>' +
    '<div class="l"><b>' + t.l2 + '</b><small>Late 2 (L2)</small></div></div>' +
    '<p class="hint">' + c.counted + ' working day(s) with punch data counted. Sundays / holidays and days whose ALOG is not uploaded yet are not counted as absent.</p>' +
    '<div class="table-wrap" style="max-height:300px"><table><thead><tr><th>Date</th><th>Day</th><th>In</th><th>Out</th><th>Hours</th><th>Status</th></tr></thead><tbody>';
  const names = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'], lab = { present: 'Present', absent: 'Absent', l1: 'Late 1', l2: 'Late 2', one: 'One entry' };
  c.days.forEach(r => {
    let tags = r.nodata ? '<span class="tag off">No data</span>' : r.off ? '<span class="tag off">' + (r.date.getDay() === 0 ? 'Sunday' : 'Holiday') + '</span>' : '';
    if (!r.nodata && r.off && r.tin) tags += '<span class="tag present">Present</span>';
    r.st.forEach(k => { if (!(r.off && k === 'present')) tags += '<span class="tag ' + k + '">' + lab[k] + '</span>'; });
    h += '<tr' + (r.st.indexOf('absent') >= 0 ? ' class="row-absent"' : '') + (r.off ? ' class="hist-off"' : '') + '><td>' + fmtDate(r.date) + '</td><td>' + names[r.date.getDay()] + '</td><td>' +
      esc(r.tin || '-') + '</td><td>' + esc(r.tout || '-') + '</td><td>' + esc(r.hrs || '-') + '</td><td>' + tags + '</td></tr>';
  });
  box.innerHTML = h + '</tbody></table></div>';
}

document.getElementById('dashBody').addEventListener('click', e => {
  const tr = e.target.closest('tr[data-code]');
  if (tr) histOpen(tr.dataset.code);
});
document.getElementById('histMonths').addEventListener('click', e => {
  const tr = e.target.closest('tr.hm');
  if (tr) { HIST.sel = tr.dataset.ym; histRender(); }
});
document.getElementById('histClose').addEventListener('click', histClose);
document.getElementById('histModal').addEventListener('click', e => { if (e.target.id === 'histModal') histClose(); });
document.addEventListener('keydown', e => { if (e.key === 'Escape' && HIST.code) histClose(); });
