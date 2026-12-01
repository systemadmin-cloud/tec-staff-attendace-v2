const XLSX = require('xlsx');
const wb = XLSX.readFile(process.argv[2], {cellStyles:true});
for (const name of ['NOV26','DEC26','Oct26']) {
  const ws = wb.Sheets[name];
  if (!ws) continue;
  console.log('===', name);
  for (let r=1; r<=4; r++) {
    const row=[];
    for (let c=1; c<=12; c++) {
      const cell=ws[XLSX.utils.encode_cell({r:r-1,c:c-1})];
      const f=cell && cell.s && cell.s.fill && cell.s.fill.fgColor ? cell.s.fill.fgColor.rgb : '';
      const font=cell && cell.s && cell.s.font ? cell.s.font.color && cell.s.font.color.rgb : '';
      row.push((f||'-')+'/'+(font||'-'));
    }
    console.log('row'+r, row.join(' '));
  }
}
