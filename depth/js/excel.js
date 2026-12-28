'use strict';
const blank=c=>!c||c.v===undefined||String(c.v).trim()==='';
function readInput(wb){
  const errors=[], rows=[];
  const add=(cat,r,c,col,why)=>errors.push([cat,r+1,c<0?'-':XLSX.utils.encode_cell({r,c}),col,why]);
  const used=wb.SheetNames.filter(n=>Object.entries(wb.Sheets[n]).some(([k,x])=>k[0]!=='!'&&!blank(x)));
  if(used.length!==1){add('File',0,-1,'-',used.length?`File has ${used.length} sheets with data (${used.join(', ')}). Only one sheet with one table is allowed.`:'The file is empty.');return {errors,rows}}
  const ws=wb.Sheets[used[0]], range=XLSX.utils.decode_range(ws['!ref']);
  let hr=0; while(hr<range.e.r){let any=false;for(let c=0;c<=range.e.c;c++)any=any||!blank(ws[XLSX.utils.encode_cell({r:hr,c})]);if(any)break;hr++}
  const at=(r,c)=>ws[XLSX.utils.encode_cell({r,c})];
  const cols=[],found=[];
  for(let c=0;c<=range.e.c;c++)if(!blank(at(hr,c))){cols.push(c);found.push(String(at(hr,c).v).trim())}
  if(found.join('|')!==HEADERS.join('|')){
    for(let i=0;i<Math.max(9,found.length);i++)if(found[i]!==HEADERS[i])add('Structure',hr,cols[i]??-1,HEADERS[i]||found[i],`Expected "${HEADERS[i]||'nothing'}", found "${found[i]||'nothing'}"`);
    return {errors,rows};
  }
  const seen=new Map();let ended=false;
  for(let r=hr+1;r<=range.e.r;r++){
    if(cols.every(c=>blank(at(r,c)))){ended=true}
    for(let c=0;c<=range.e.c;c++)if(!blank(at(r,c))&&(ended||!cols.includes(c)))add('Extra content',r,c,'-','Only one table is allowed. Delete this cell.');
    if(ended)continue;
    const v=cols.map((c,i)=>{
      const x=at(r,c);
      if(blank(x))add('Empty cell',r,c,HEADERS[i],'Empty value. Enter 0 if the value is zero.');
      else if(i===1){if(x.t!=='s')add('Data type',r,c,HEADERS[i],'Item must be text')}
      else if(x.t!=='n'||!isFinite(x.v))add('Data type',r,c,HEADERS[i],'Invalid numeric value');
      return x?.v;
    });
    if(typeof v[0]==='number'){
      if(!Number.isInteger(v[0])||v[0]<1)add('Sr.No',r,cols[0],'Sr.No','Must be a positive whole number');
      else if(seen.has(v[0]))add('Sr.No',r,cols[0],'Sr.No','Duplicate of row '+seen.get(v[0]));
      else seen.set(v[0],r+1);
    }
    if(v.every((x,i)=>i===1||typeof x==='number'))check(v).forEach(([i,t])=>add('Calculation mismatch',r,cols[i],HEADERS[i],v[1]+': '+t));
    rows.push({row:r+1,v});
  }
  if(!rows.length)add('Structure',hr,-1,'-','No data rows');
  return {errors,rows};
}
function buildWorkbook(rows,R){
  const A=(r,c)=>XLSX.utils.encode_cell({r,c}), line={style:'thin'};
  const border={top:line,bottom:line,left:line,right:line};
  const cell=(v,head,f)=>{const o={v,t:typeof v==='number'?'n':'s',s:{border,font:{name:'Arial',sz:10,bold:!!head},alignment:{horizontal:head?'center':typeof v==='number'?'right':'left',vertical:'center',wrapText:!!head}}};
    if(head)o.s.fill={fgColor:{rgb:'DBE3E6'}};else if(typeof v==='number')o.z='0.000';if(f)o.f=f;return o};
  const sheet=(data,title,merges,widths)=>{const ws={},w=widths.length;
    data.forEach((row,r)=>row.forEach((c,i)=>{if(c)ws[A(r,i)]=c}));
    ws['!ref']='A1:'+A(data.length-1,w-1);ws['!cols']=widths.map(wch=>({wch}));
    ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:w-1}},...merges];ws.A1=cell(title,true);return ws};
  const n=R.intervals.length, size=R.intervals[0][1], N=n+2; // two spare intervals for later edits
  const m=[[],HEADERS.concat('Status').map(h=>cell(h,true))];
  rows.forEach((x,i)=>{const r=i+3,v=x.v,row=v.map(q=>cell(q));row[0].z='0';
    row[4]=cell(v[2]-v[3],0,`C${r}-D${r}`);
    
    row[8]=cell(v[5]+v[6]+row[7].v,0,`F${r}+G${r}+H${r}`);
    row.push(cell('OK',0,`IF(COUNT(C${r},D${r},F${r},G${r},H${r})<5,"ERROR: empty or text value",IF(MIN(F${r}:H${r})<-0.0005,"ERROR: negative quantity",IF(ABS(I${r}-E${r})>0.0005,"ERROR: Depth and Total Depth should be the same, but here they are not. Depth = "&TEXT(E${r},"0.000")&", Total Depth = "&TEXT(I${r},"0.000")&", difference = "&TEXT(I${r}-E${r},"0.000")&" m",IF(I${r}>${+(N*size).toFixed(6)}+0.0005,"ERROR: too deep, export again","OK"))))`));
    m.push(row)});
  const names=Array.from({length:N},(_,i)=>(i*size).toFixed(2)+' - '+((i+1)*size).toFixed(2)).concat('Total','Difference');
  const h1=[cell('Sr.No',true),cell('Item',true)],h2=[cell('',true),cell('',true)],merges=[0,1].map(c=>({s:{r:1,c},e:{r:2,c}}));
  const widths=[7,18];
  names.forEach((t,i)=>{const c=2+i*4;h1.push(cell(t,true),cell('',true),cell('',true),null);h2.push(...['Soil','SR','HR'].map(q=>cell(q,true)),null);merges.push({s:{r:1,c},e:{r:1,c:c+2}});widths.push(9,9,9,3)});
  const b=[[],h1,h2];
  rows.forEach((x,i)=>{const r=i+3,M=c=>`Measurement!${c}${r}`,line2=[cell(x.v[0],0,M('A')),cell(x.v[1],0,M('B'))];line2[0].z='0';
    const tops=['0',M('F'),`(${M('F')}+${M('G')})`], ends=[M('F'),`(${M('F')}+${M('G')})`,M('I')];
    for(let j=0;j<N;j++){for(let k=0;k<3;k++)line2.push(cell(R.results[i][j]?.[k]??0,0,`IF(${M('J')}<>"OK","ERROR",MAX(0,MIN(${ends[k]},${+((j+1)*size).toFixed(6)})-MAX(${tops[k]},${+(j*size).toFixed(6)})))`));line2.push(null)}
    for(let k=0;k<3;k++)line2.push(cell(x.v[5+k],0,Array.from({length:N},(_,j)=>A(i+3,2+j*4+k)).join('+').replace(/^/,'SUM(').replace(/\+/g,',')+')'));
    line2.push(null);
    for(let k=0;k<3;k++)line2.push(cell(0,0,`${A(i+3,2+N*4+k)}-${M('FGH'[k])}`));
    b.push(line2)});
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,sheet(m,'MEASUREMENT SHEET',[],[7,18,...Array(7).fill(12),110]),'Measurement');
  XLSX.utils.book_append_sheet(wb,sheet(b,'DEPTH BREAKUP (m)',merges,widths),'Depth Breakup');
  return wb;
}
