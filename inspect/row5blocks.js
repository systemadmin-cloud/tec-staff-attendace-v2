const XLSX = require('xlsx');
const wb = XLSX.readFile(process.argv[2], {cellDates:false});
for (const name of ['NOV26','DEC26']) {
  const ws = wb.Sheets[name];
  console.log('===', name);
  const range = XLSX.utils.decode_range(ws['!ref']);
  // find header row 2, blocks start at G; collect starts of In columns until Consolidated
  const hdr = [];
  for (let c=6; c<=range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({r:1,c})];
    hdr.push(cell ? String(cell.v).trim() : '');
  }
  let cons = hdr.indexOf('Late');
  let starts=[];
  for (let i=0;i<hdr.length;i++) if (hdr[i]==='In' || hdr[i]==='In ') starts.push(6+i);
  console.log('blocks', starts.length, 'consLateCol', cons>=0?6+cons:null);
  // find PRASAD row (col C)
  let row=null;
  for (let r=0;r<=range.e.r;r++){ const c=ws[XLSX.utils.encode_cell({r,c:2})]; if(c && String(c.v).indexOf('PRASAD')>=0){row=r;break;} }
  console.log('PRASAD row', row+1);
  const out=[];
  starts.forEach((c,i)=>{
    const top=ws[XLSX.utils.encode_cell({r:0,c})];
    const inC=ws[XLSX.utils.encode_cell({r:row,c})];
    const outC=ws[XLSX.utils.encode_cell({r:row,c:c+1})];
    const dt=top? XLSX.SSF.format('dd-mm-yyyy', top.v):'';
    if ((inC&&inC.v!=='')||(outC&&outC.v!=='')) out.push((i+1)+':'+dt+' '+ (inC?inC.v:'') +'/'+(outC?outC.v:''));
  });
  console.log(out.join('\n'));
}
