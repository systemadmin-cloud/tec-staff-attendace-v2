const XLSX = require('xlsx');
const wb = XLSX.readFile(process.argv[2], {cellDates:false});
for (const name of ['NOV26','DEC26']) {
  const ws = wb.Sheets[name];
  const range=XLSX.utils.decode_range(ws['!ref']);
  let cons=null; for(let c=6;c<=range.e.c;c++){const t=ws[XLSX.utils.encode_cell({r:0,c})]; if(t&&String(t.v).toLowerCase().includes('consolidated')){cons=c;break;}}
  const starts=[]; for(let c=6;c<cons;c++){const h=ws[XLSX.utils.encode_cell({r:1,c})]; if(h&&String(h.v).trim()==='In') starts.push(c);}
  const widths=starts.map((s,i)=> (i+1)+':'+(starts[i+1]||cons)-s);
  console.log(name, widths.join(' '));
}
