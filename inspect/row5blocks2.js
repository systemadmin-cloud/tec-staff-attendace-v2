const XLSX = require('xlsx');
const wb = XLSX.readFile(process.argv[2], {cellDates:false});
for (const name of ['NOV26','DEC26']) {
  const ws = wb.Sheets[name];
  console.log('===', name);
  const range = XLSX.utils.decode_range(ws['!ref']);
  let cons=null;
  for (let c=6;c<=range.e.c;c++){ const t=ws[XLSX.utils.encode_cell({r:0,c})]; if(t && String(t.v).toLowerCase().indexOf('consolidated')>=0){cons=c;break;} }
  const starts=[];
  for (let c=6;c<cons;c++){ const h=ws[XLSX.utils.encode_cell({r:1,c})]; if(h && String(h.v).trim()==='In') starts.push(c); }
  console.log('blocks', starts.length, 'cons', cons);
  let row=null;
  for (let r=0;r<=range.e.r;r++){ const c=ws[XLSX.utils.encode_cell({r,c:2})]; if(c && String(c.v).indexOf('PRASAD')>=0){row=r;break;} }
  console.log('PRASAD row', row+1);
  const out=[];
  starts.forEach((c,i)=>{
    const top=ws[XLSX.utils.encode_cell({r:0,c})];
    const inC=ws[XLSX.utils.encode_cell({r:row,c})];
    const outC=ws[XLSX.utils.encode_cell({r:row,c:c+1})];
    const dt=top? XLSX.SSF.format('dd-mm-yyyy', top.v):'';
    if ((inC&&inC.v!=='')||(outC&&outC.v!=='')) out.push((i+1)+':'+dt+' '+ (inC?XLSX.SSF.format('h:mm',inC.v):'') +'/'+(outC?XLSX.SSF.format('h:mm',outC.v):''));
  });
  console.log(out.join('\n'));
}
