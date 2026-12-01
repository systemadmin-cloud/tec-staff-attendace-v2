const XLSX = require('xlsx');
const path = require('path');
const wb = XLSX.readFile(path.join(__dirname, 'staff.xlsx'), { cellStyles: true, cellDates: true, cellFormula: true, sheetStubs: true });
for (const name of ['DEC26','NOV26','Oct26','SEP26','AUG26','July26']) {
  const ws = wb.Sheets[name];
  if (!ws) continue;
  const range = XLSX.utils.decode_range(ws['!ref']);
  // find header row: row where col A == S.NO
  let hr = -1;
  for (let r = 0; r <= Math.min(range.e.r, 12); r++) {
    const cell = ws[XLSX.utils.encode_cell({r, c:0})];
    if (cell && String(cell.v).trim().toUpperCase() === 'S.NO') { hr = r; break; }
  }
  console.log('\n===', name, 'headerRow', hr+1, 'ref', ws['!ref'], '===');
  if (hr < 0) continue;
  const hdr = [];
  for (let c = 0; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({r: hr, c})];
    hdr.push(cell ? String(cell.v).trim() : '');
  }
  const top = [];
  for (let c = 0; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({r: hr-1, c})];
    top.push(cell ? (cell.w !== undefined ? cell.w : String(cell.v)) : '');
  }
  // find consolidated
  let cons = -1;
  for (let c = 0; c < top.length; c++) if (top[c].toLowerCase().includes('consolidated')) { cons = c; break; }
  console.log('consolidated col', cons+1, top[cons]);
  const starts = [];
  for (let c = 6; c < (cons<0?hdr.length:cons); c++) if (hdr[c].toLowerCase() === 'in') starts.push(c);
  console.log('day blocks', starts.length);
  for (let i = 0; i < starts.length; i++) {
    const s = starts[i];
    const e = (i+1<starts.length ? starts[i+1]-1 : (cons>0?cons-1:s+8));
    const vals = [];
    for (let c=s;c<=e;c++) vals.push(hdr[c]||'·');
    console.log('day', i+1, 'cols', XLSX.utils.encode_col(s)+'-'+XLSX.utils.encode_col(e), 'header', JSON.stringify(vals.join(',')), 'stored', JSON.stringify(top[s]), 'rawV', JSON.stringify((ws[XLSX.utils.encode_cell({r:hr-1,c:s})]||{}).v));
  }
  // check for In headers after consolidated
  const after = [];
  for (let c = cons+1; c < hdr.length; c++) if (hdr[c].toLowerCase() === 'in') after.push(c+1);
  console.log('In headers after consolidated:', after.join(','));
}
