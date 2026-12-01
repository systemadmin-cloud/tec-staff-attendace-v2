const XLSX = require('xlsx');
const path = require('path');
const wb = XLSX.readFile(path.join(__dirname, 'staff.xlsx'), { cellStyles: true, cellDates: true, cellFormula: true, sheetStubs: true });
function fill(cell) {
  if (!cell || !cell.s || !cell.s.fill || !cell.s.fill.fgColor) return '';
  const f = cell.s.fill;
  return (f.patternType || '') + ':' + (f.fgColor.rgb || f.fgColor.theme || f.fgColor.indexed || '') + '@' + (f.bgColor && (f.bgColor.rgb || f.bgColor.indexed) || '');
}
for (const name of ['DEC26','NOV26','Oct26']) {
  const ws = wb.Sheets[name];
  const range = XLSX.utils.decode_range(ws['!ref']);
  let hr = -1;
  for (let r = 0; r <= 12; r++) { const c = ws[XLSX.utils.encode_cell({r,c:0})]; if (c && String(c.v).trim().toUpperCase()==='S.NO'){hr=r;break;} }
  const hdr = [], top = [];
  for (let c = 0; c <= range.e.c; c++) {
    const a = ws[XLSX.utils.encode_cell({r:hr,c})], b = ws[XLSX.utils.encode_cell({r:hr-1,c})];
    hdr.push(a?String(a.v).trim():''); top.push(b?b:null);
  }
  let cons = top.findIndex(x => x && String(x.v).toLowerCase().includes('consolidated'));
  const starts=[]; for(let c=6;c<cons;c++) if(hdr[c].toLowerCase()==='in') starts.push(c);
  console.log('\n===',name,'===');
  for(let i=0;i<starts.length;i++){
    const s=starts[i], e=(i+1<starts.length?starts[i+1]-1:cons-1);
    const t=top[s];
    const headFill=fill(t);
    const dataFill=fill(ws[XLSX.utils.encode_cell({r:hr+1,c:s})]);
    const label=fill(ws[XLSX.utils.encode_cell({r:hr,c:s})]);
    console.log('day',i+1,'width',e-s+1,'date',JSON.stringify(t?(t.w??t.v):''),'headFill',headFill,'hdrFill',label,'dataFill',dataFill);
  }
}
