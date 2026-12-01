const XLSX = require('xlsx');
const path = require('path');
const wb = XLSX.readFile(path.join(__dirname, 'staff.xlsx'), { cellStyles: true, cellDates: true, cellFormula: true, sheetStubs: true });
for (const name of ['DEC26','NOV26','Oct26']) {
  const ws = wb.Sheets[name];
  const range = XLSX.utils.decode_range(ws['!ref']);
  let hr=-1; for(let r=0;r<=12;r++){const c=ws[XLSX.utils.encode_cell({r,c:0})];if(c&&String(c.v).trim().toUpperCase()==='S.NO'){hr=r;break;}}
  let last=hr; for(let r=hr+1;r<=range.e.r;r++){const c=ws[XLSX.utils.encode_cell({r,c:1})],n=ws[XLSX.utils.encode_cell({r,c:2})];if((c&&String(c.v).trim())||(n&&String(n.v).trim()))last=r;}
  const hdr=[],top=[];
  for(let c=0;c<=range.e.c;c++){const a=ws[XLSX.utils.encode_cell({r:hr,c})],b=ws[XLSX.utils.encode_cell({r:hr-1,c})];hdr.push(a?String(a.v).trim():'');top.push(b?(b.w??b.v):'');}
  let cons=top.findIndex(x=>String(x).toLowerCase().includes('consolidated'));
  const starts=[];for(let c=6;c<cons;c++)if(hdr[c].toLowerCase()==='in')starts.push(c);
  console.log('\n===',name,'header row',hr+1,'staff rows',hr+2,'..',last+1,'===');
  starts.forEach((s,i)=>{
    let inCount=0,outCount=0;
    for(let r=hr+1;r<=last;r++){
      const a=ws[XLSX.utils.encode_cell({r,c:s})],b=ws[XLSX.utils.encode_cell({r,c:s+1})];
      if(a&&a.v!==undefined&&a.v!=='')inCount++;
      if(b&&b.v!==undefined&&b.v!=='')outCount++;
    }
    console.log('day',String(i+1).padStart(2),'col',XLSX.utils.encode_col(s),'date',String(top[s]).padEnd(24),'in',inCount,'out',outCount);
  });
}
