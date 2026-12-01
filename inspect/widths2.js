const XLSX = require('xlsx');
const wb = XLSX.readFile(process.argv[2], {cellDates:false});
for (const name of ['NOV26','DEC26','Oct26']) {
  const ws = wb.Sheets[name];
  const range=XLSX.utils.decode_range(ws['!ref']);
  let cons=-1;
  for(let c=6;c<=range.e.c;c++){const t=ws[XLSX.utils.encode_cell({r:0,c})]; if(t&&String(t.v).toLowerCase().indexOf('consolidated')>=0){cons=c;break;}}
  const starts=[];
  for(let c=6;c<cons;c++){const h=ws[XLSX.utils.encode_cell({r:1,c})]; if(h&&String(h.v).trim()==='In') starts.push(c);}
  const out=[];
  for(let i=0;i<starts.length;i++){
    const next=(i+1<starts.length)?starts[i+1]:cons;
    out.push((i+1)+':'+(next-starts[i]));
  }
  console.log(name,'cons',cons,'blocks',starts.length,'widths',out.join(' '));
}
