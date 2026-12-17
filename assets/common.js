/* shared by index.html / admin.html / attendance.html */
const DEFAULT_SYNC_URL = 'https://script.google.com/macros/s/AKfycbzelDMZprshp88RfWL-DVMEOK6XOooyj-DLHDGZPLutD-X3QjXwu1km3Cesxzrb_UdP/exec';
// The web app URL can be changed from the dashboard (Test connection > "Change URL") and is remembered in this browser.
// A NEW deployment in Apps Script gets a NEW URL; "Manage deployments > New version" keeps the old one.
let SYNC_URL = DEFAULT_SYNC_URL;
try { const u = localStorage.getItem('attendance_sync_url'); if (u && /^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/.test(u)) SYNC_URL = u; } catch (e) {}
const SYNC_SECRET = 'tec';   // must match WEB.SECRET in WebUpload.gs
const STORAGE_KEY = 'attendance_staff_master_v1';

const seedMaster = [{"code":"1","name":"DR.M.VENKATESAN","dept":"Mechanical","type":"FULL TIME","designation":"PRINCIPAL"},{"code":"38","name":"DR.SUBBARAJ.S","dept":"Mechanical","type":"FULL TIME","designation":"PRINCIPAL"},{"code":"56","name":"PRASAD.A","dept":"Mechanical","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"2","name":"PRABU S","dept":"Mechanical","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"35","name":"ANITHAPRABHA.R","dept":"AIDS","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"44","name":"ABDULBAKI.M","dept":"AIDS","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"12","name":"SANGEETHA B","dept":"AIDS","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"5","name":"GNANASOWNDER R","dept":"CIVIL","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"7","name":"SRIKANTHAN L","dept":"CIVIL","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"31","name":"GAYATHRI.S","dept":"CSE","type":"PART TIME","designation":"TEACHING STAFF"},{"code":"19","name":"SARANYA.B.S","dept":"CSE","type":"PART TIME","designation":"TEACHING STAFF"},{"code":"29","name":"KRITHIKAVIJAY","dept":"CSE","type":"PART TIME","designation":"TEACHING STAFF"},{"code":"6","name":"CINTHIYA M","dept":"CSE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"33","name":"BEULAHPRETTY.D","dept":"CSE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"40","name":"MULLAI B","dept":"CSE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"54","name":"MENAKA","dept":"CSE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"26","name":"ALBINJANET.J","dept":"ECE","type":"PART TIME","designation":"TEACHING STAFF"},{"code":"3","name":"HARIDHA P","dept":"ECE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"13","name":"DR.G.SHANTHI","dept":"ECE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"55","name":"BHUVANESWARI","dept":"ECE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"70","name":"SINDHUJA.G","dept":"NEW IN AUG'26","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"71","name":"LATHA.C","dept":"NEW IN AUG'26","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"30","name":"KAVIARASU.K","dept":"EEE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"4","name":"SUBATHRA DEVI","dept":"EEE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"10","name":"LAKSHMI PRABHA T","dept":"EEE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"57","name":"SUVETHA.T.J","dept":"IT","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"14","name":"NIVYASHREE.P","dept":"IT","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"58","name":"MONISHA.R","dept":"ENGLISH","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"51","name":"MASILAMANI.V","dept":"PHYSICS","type":"PART TIME","designation":"TEACHING STAFF"},{"code":"34","name":"DR.ARTHI.A.P","dept":"PHYSICS","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"8","name":"CHRISTINA S","dept":"CHEMISTRY","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"21","name":"ASHA.R","dept":"CHEMISTRY","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"17","name":"NARGISBANU A J","dept":"MATHEMATICS","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"20","name":"GRACEE NIXON.J","dept":"MATHEMATICS","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"9","name":"SUDHA P","dept":"MATHEMATICS","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"36","name":"PANIMALAR.A","dept":"MBA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"37","name":"SHERLIN JEBA ANGEL.C","dept":"MBA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"49","name":"TAMILAZHAGAN.S","dept":"MBA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"63","name":"BINUJOSHEP.J","dept":"MBA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"50","name":"JESSICA DEBORAH.S","dept":"MBA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"53","name":"DR.P.SENTHILKUMARI","dept":"MCA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"39","name":"POORNIMAKUMAR","dept":"MCA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"52","name":"RAJESHWARI.B","dept":"MCA","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"62","name":"RAMESHKUMAR.V","dept":"PED","type":"FULL TIME","designation":"NON TEACHING"},{"code":"59","name":"BHARATHISELVAN.P","dept":"LIBRARIAN","type":"FULL TIME","designation":"NON TEACHING"},{"code":"11","name":"PRITHIV.M","dept":"PLACEMENT","type":"FULL TIME","designation":"NON TEACHING"},{"code":"22","name":"SHEELA.J","dept":"RECEPTION","type":"FULL TIME","designation":"NON TEACHING"},{"code":"25","name":"NANDAKUMAR.P.S","dept":"ASST. AO","type":"FULL TIME","designation":"NON TEACHING"},{"code":"15","name":"RADHALAKSHMI","dept":"ACCOUNTANT","type":"PART TIME","designation":"NON TEACHING"},{"code":"23","name":"PREMARAJ.S","dept":"ADMIN","type":"FULL TIME","designation":"NON TEACHING"},{"code":"24","name":"MANJU.K","dept":"ADMIN","type":"FULL TIME","designation":"NON TEACHING"},{"code":"16","name":"BENIFER.V","dept":"SYSTEM ADMIN","type":"FULL TIME","designation":"NON TEACHING"},{"code":"68","name":"ANNAMALAI.B","dept":"SYSTEM ADMIN","type":"FULL TIME","designation":"NON TEACHING"},{"code":"67","name":"RATHINAVEL.S","dept":"SYSTEM ADMIN","type":"FULL TIME","designation":"NON TEACHING"},{"code":"65","name":"SURYA.S","dept":"SOCIAL MEDIA","type":"FULL TIME","designation":"NON TEACHING"},{"code":"27","name":"KUMAR.D","dept":"DRIVER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"69","name":"VELMURUGAN.M.T","dept":"DRIVER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"64","name":"MANIKANDAN.V","dept":"SITE MANAGER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"43","name":"TAMILARASAN.R","dept":"ELECTRICIAN","type":"FULL TIME","designation":"NON TEACHING"},{"code":"42","name":"KOLANJINATHAN.K","dept":"PLUMBER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"45","name":"MALLIKA","dept":"SCAVANGER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"47","name":"MALATHI","dept":"SCAVANGER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"60","name":"SHAKILA","dept":"SWEEPER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"61","name":"MURUGAMMAL","dept":"SWEEPER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"46","name":"MURUGESHWARI","dept":"SWEEPER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"48","name":"UMA.B","dept":"SWEEPER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"28","name":"KOLANJIYAPPAN.C","dept":"GARDENER","type":"FULL TIME","designation":"NON TEACHING"},{"code":"72","name":"RAJU","dept":"CIVIL","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"73","name":"MOHANA D","dept":"ECE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"74","name":"GUNASHANGARI S","dept":"CSE","type":"FULL TIME","designation":"TEACHING STAFF"},{"code":"75","name":"FAIZUL HASAN N","dept":"MCA","type":"FULL TIME","designation":"TEACHING STAFF"}];

let staffMaster = [];
try {
  const saved = localStorage.getItem(STORAGE_KEY);
  staffMaster = saved ? JSON.parse(saved) : seedMaster.slice();
} catch (e) {
  staffMaster = seedMaster.slice();
}


function saveMaster() {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(staffMaster)); } catch (e) {}
}

function masterMap() {
  const m = {};
  staffMaster.forEach(s => { m[normalizeEnno(s.code)] = s; });
  return m;
}

function normalizeEnno(v) {
  const s = String(v).trim();
  const n = Number(s);
  if (!isNaN(n) && s !== '') return String(n); // strips leading zeros: "00000016" -> "16"
  return s;
}

function fmtHM(hours) {
  const totalMin = Math.round(hours * 60);
  return Math.floor(totalMin/60) + ':' + String(totalMin%60).padStart(2,'0');
}

function fmtTimeHM(d) {
  if (!d) return '';
  return String(d.getHours()).padStart(2,'0') + ':' + String(d.getMinutes()).padStart(2,'0');
}

function daysInMonth(year, month1to12) {
  return new Date(year, month1to12, 0).getDate();
}

function populateDeptList() {
  const depts = Array.from(new Set(staffMaster.map(s => s.dept).filter(Boolean))).sort();
  const dl = document.getElementById('deptList');
  if (!dl) return;
  dl.innerHTML = '';
  depts.forEach(d => { const opt = document.createElement('option'); opt.value = d; dl.appendChild(opt); });
}

function findDeptInsertIndex(dept) {
  const norm = dept.trim().toLowerCase();
  let lastIdx = -1;
  staffMaster.forEach((s, i) => { if (s.dept.trim().toLowerCase() === norm) lastIdx = i; });
  return lastIdx === -1 ? staffMaster.length : lastIdx + 1;
}

function dateKey(d) { return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0'); }

function fmtDate(d) { return String(d.getDate()).padStart(2,'0') + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + d.getFullYear(); }

function fmtTime(d) { return String(d.getHours()).padStart(2,'0') + ':' + String(d.getMinutes()).padStart(2,'0') + ':' + String(d.getSeconds()).padStart(2,'0'); }

function esc(t) { return String(t === undefined || t === null ? '' : t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

// Late cut-off and holidays are typed on the Attendance page and remembered here, so every page uses the same values.
function lsGet_(k) { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } }
function parseHolidaySet() {
  const el = document.getElementById('holidayInput');
  const raw = (el ? el.value : lsGet_('attendance_holidays')).trim();
  const set = new Set();
  if (!raw) return set;
  raw.split(',').forEach(s => { const t = s.trim(); if (t) set.add(t); });
  return set;
}
function parseCutoffMinutes() {
  const el = document.getElementById('lateCutoff');
  const raw = (el ? el.value : lsGet_('attendance_cutoff')).trim();
  const m = raw.match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return 8 * 60 + 30;
  return Number(m[1]) * 60 + Number(m[2]);
}
