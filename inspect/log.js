const XLSX = require('xlsx');
const path = require('path');
const wb = XLSX.readFile(path.join(__dirname, 'staff.xlsx'), { cellDates: true });
const ws = wb.Sheets['Merge_Log'];
const rows = XLSX.utils.sheet_to_json(ws, {header:1, raw:false, defval:''});
const map = {};
for(let i=1;i<rows.length;i++){
  const r=rows[i]; if(!r[0]) continue;
  const k=[r[1],r[2],r[3]].join(' | ');
  map[k]=(map[k]||0)+1;
}
Object.keys(map).sort().forEach(k=>console.log(k, map[k]));
console.log('total', rows.length-1);
// show last 30 rows
console.log('\nLAST 30');
rows.slice(-30).forEach(r=>console.log(r.join(' | ')));
