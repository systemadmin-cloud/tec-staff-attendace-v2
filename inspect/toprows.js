const XLSX = require('xlsx');
const wb = XLSX.readFile(process.argv[2], {cellStyles:true});
for (const name of ['NOV26','DEC26','Oct26']) {
  const ws = wb.Sheets[name];
  if (!ws) continue;
  console.log('===', name, 'ref', ws['!ref'], 'merges', (ws['!merges']||[]).length);
  for (let r=1; r<=7; r++) {
    const row=[];
    for (let c=1; c<=12; c++) {
      const cell=ws[XLSX.utils.encode_cell({r:r-1,c:c-1})];
      row.push(cell?String(cell.v).replace(/\n/g,'\\n'):'');
    }
    console.log(r, JSON.stringify(row));
  }
  const widths = ws['!cols'] ? ws['!cols'].slice(0,12).map(x=>x && x.wpx || 0) : [];
  console.log('widths', widths.join(','));
}
