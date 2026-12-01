const XLSX = require('xlsx');
const path = require('path');
const wb = XLSX.readFile(path.join(__dirname, 'staff.xlsx'), { cellStyles: true, cellDates: true, cellFormula: true, sheetStubs: true });
const ws = wb.Sheets['NOV26'];
const range = XLSX.utils.decode_range(ws['!ref']);
let hr=1; let last=78;
// find row for code 56 / PRASAD
for(let r=hr+1;r<=range.e.r;r++){
  const c=ws[XLSX.utils.encode_cell({r,c:1})];
  if(c && String(c.v).trim()==='56'){
    console.log('row',r+1,'name',ws[XLSX.utils.encode_cell({r,c:2})].v);
    const hdr=[],top=[];
    for(let cc=0;cc<=range.e.c;cc++){const a=ws[XLSX.utils.encode_cell({r:hr,c:cc})],b=ws[XLSX.utils.encode_cell({r:hr-1,c:cc})];hdr.push(a?String(a.v).trim():'');top.push(b?(b.w??b.v):'');}
    let cons=top.findIndex(x=>String(x).toLowerCase().includes('consolidated'));
    const starts=[];for(let cc=6;cc<cons;cc++)if(hdr[cc].toLowerCase()==='in')starts.push(cc);
    starts.forEach((s,i)=>{
      const a=ws[XLSX.utils.encode_cell({r,c:s})],b=ws[XLSX.utils.encode_cell({r,c:s+1})];
      console.log('block',i+1,'date',String(top[s]).padEnd(24),'in',a?(a.w??a.v):'', 'out',b?(b.w??b.v):'');
    });
    break;
  }
}
