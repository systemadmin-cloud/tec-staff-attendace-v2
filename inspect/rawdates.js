const XLSX = require('xlsx');
const path = require('path');
const wb = XLSX.readFile(path.join(__dirname, 'staff.xlsx'), { cellStyles: true, cellDates: false, cellFormula: true, sheetStubs: true });
for (const name of ['DEC26','NOV26','Oct26']) {
  const ws = wb.Sheets[name];
  console.log('\n===',name,'===');
  for (const addr of ['G1','P1','AQ1','JE1','F1']) {
    const c = ws[addr];
    console.log(addr, c ? {t:c.t, v:c.v, w:c.w, z:c.z} : null);
  }
}
console.log('date1904', wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
