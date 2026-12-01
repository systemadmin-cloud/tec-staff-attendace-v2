const XLSX = require('xlsx');
const path = require('path');
const wb = XLSX.readFile(path.join(__dirname, 'staff.xlsx'), { cellStyles: true, cellDates: true, cellFormula: true, sheetStubs: true });
console.log('Sheets:', wb.SheetNames.join(', '));
console.log('Count:', wb.SheetNames.length);
for (const name of wb.SheetNames) {
  const ws = wb.Sheets[name];
  console.log('\n=== ' + name + ' ===');
  console.log('!ref', ws['!ref']);
  console.log('merges', (ws['!merges'] || []).length);
  // print first 4 rows first 8 cols and around consolidated
  const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
  const lastCol = range.e.c;
  const lastRow = Math.min(range.e.r, 8);
  for (let r = 0; r <= lastRow; r++) {
    const vals = [];
    for (let c = 0; c < Math.min(lastCol + 1, 12); c++) {
      const cell = ws[XLSX.utils.encode_cell({r, c})];
      vals.push(cell ? (cell.f !== undefined ? '{=' + cell.f + '}' : (cell.w !== undefined ? cell.w : cell.v)) : '');
    }
    console.log('r' + (r+1) + ':', vals.join(' | '));
  }
  // any cell containing "Consolidated"
  for (let r = 0; r <= Math.min(range.e.r, 10); r++) {
    for (let c = 0; c <= lastCol; c++) {
      const cell = ws[XLSX.utils.encode_cell({r, c})];
      if (cell && String(cell.v || '').toLowerCase().includes('consolidat')) {
        console.log('Consolidated at', XLSX.utils.encode_cell({r,c}), 'col', c+1, 'row', r+1);
        // print header row 2 and formulas for first staff row around consolidated
        const hdrRow = r + 1;
        const cols = [];
        for (let cc = Math.max(0, c-5); cc <= Math.min(lastCol, c+12); cc++) {
          const h = ws[XLSX.utils.encode_cell({r: hdrRow, c: cc})];
          const h2 = ws[XLSX.utils.encode_cell({r: hdrRow+1, c: cc})];
          cols.push((cc+1) + ':' + (h?h.v:'') + '/' + (h2?h2.v:''));
        }
        console.log('headers+row:', cols.join(' ; '));
      }
    }
  }
  // print row 3 (first staff) last 12 columns
  const rr = 2;
  const vals = [];
  for (let c = Math.max(0, lastCol - 15); c <= lastCol; c++) {
    const cell = ws[XLSX.utils.encode_cell({r: rr, c})];
    vals.push((c+1) + '=' + (cell ? (cell.f !== undefined ? '{=' + cell.f + '}' : cell.w ?? cell.v) : ''));
  }
  console.log('first staff tail:', vals.join(' | '));
}
