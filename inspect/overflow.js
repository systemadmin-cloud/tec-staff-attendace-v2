const XLSX = require('xlsx');
const wb = XLSX.readFile(process.argv[2], {cellDates:false});
for (const name of ['NOV26','DEC26']) {
  const ws=wb.Sheets[name]; const range=XLSX.utils.decode_range(ws['!ref']);
  let cons=-1; for(let c=6;c<=range.e.c;c++){const t=ws[XLSX.utils.encode_cell({r:0,c})]; if(t&&String(t.v).toLowerCase().includes('consolidated')){cons=c;break;}}
  const starts=[]; for(let c=6;c<cons;c++){const h=ws[XLSX.utils.encode_cell({r:1,c})]; if(h&&String(h.v).trim()==='In') starts.push(c);}
  let lastStart=starts[starts.length-1];
  let count=0, people=[];
  for(let r=2;r<=range.e.r;r++){
    const c1=ws[XLSX.utils.encode_cell({r,c:lastStart})]; const c2=ws[XLSX.utils.encode_cell({r,c:lastStart+1})];
    if((c1&&c1.v!==''&&c1.v!==0)||(c2&&c2.v!==''&&c2.v!==0)){count++; const nm=ws[XLSX.utils.encode_cell({r,c:2})]; people.push((nm?nm.v:'row'+(r+1)));}
  }
  console.log(name,'last block people with data',count,people.slice(0,10).join(', '));
}
