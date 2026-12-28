'use strict';
const $=id=>document.getElementById(id), PAGE=200;
let rows=null,R=null,page=0,job=0;
const esc=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');
const table=(head,body)=>`<div class="wrap"><table><tr>${head.map(h=>`<th>${esc(h)}</th>`).join('')}</tr>${body.map(r=>`<tr>${r.map(v=>`<td>${esc(v)}</td>`).join('')}</tr>`).join('')}</table></div>`;
const msg=(k,t)=>`<div class="msg ${k}">${t}</div>`;
const fmt=v=>v.map((x,i)=>i>1?x.toFixed(3):x);
function clearOut(){R=null;page=0;$('out').innerHTML='';$('dl').disabled=true}
function reset(){job++;rows=null;clearOut();$('file').value='';$('name').textContent='No file selected';$('status').innerHTML='';$('go').disabled=true}
$('reset').onclick=reset;
$('file').onchange=async e=>{
  const f=e.target.files[0];if(!f)return;reset();const me=job;$('name').textContent=f.name;$('status').innerHTML=msg('warn','Reading file…');
  try{
    const buf=await f.arrayBuffer();if(me!==job)return;
    const sig=new Uint8Array(buf.slice(0,2));
    if(!/\.xlsx?$/i.test(f.name)||!(sig[0]===80&&sig[1]===75||sig[0]===208&&sig[1]===207))throw Error('Only real Excel files (.xlsx or .xls) are allowed.');
    const x=readInput(XLSX.read(buf,{type:'array'}));
    if(x.errors.length){
      const empty=x.errors.some(q=>q[0]==='Empty cell');
      $('status').innerHTML=msg('bad',`Excel file validation failed (${x.errors.length} errors). Please correct the errors below and upload the file again.`+(empty?' Enter 0 wherever the value is zero. Empty cells are not allowed.':''))+table(['Category','Row','Cell','Column','Reason'],x.errors.slice(0,2000));
    }else{rows=x.rows;$('go').disabled=false;$('status').innerHTML=msg('ok',`Excel file validated successfully! All required columns are present and no empty or invalid cells were found. ${rows.length} records.`)}
  }catch(err){$('status').innerHTML=msg('bad','Could not read this file: '+esc(err.message))}
};
$('size').oninput=clearOut;
$('go').onclick=()=>{clearOut();show()};
const EDIT=[2,3,5,6,7];
function show(){
  const start=page*PAGE,pages=Math.ceil(rows.length/PAGE);
  let h='<h2>Input data (GL, FL, SOIL, SR and HR can be edited)</h2>';
  if(pages>1)h+=`<p><button onclick="page--;show()" ${page?'':'disabled'}>Previous</button> Page ${page+1} of ${pages} <button onclick="page++;show()" ${page<pages-1?'':'disabled'}>Next</button></p>`;
  h+=`<div class="wrap"><table><tr>${HEADERS.map(x=>`<th>${x}</th>`).join('')}</tr>`+rows.slice(start,start+PAGE).map((r,j)=>'<tr>'+r.v.map((v,i)=>EDIT.includes(i)?`<td><input type="number" step="0.001" data-r="${start+j}" data-c="${i}" value="${num(v)}" aria-label="${HEADERS[i]} of ${esc(r.v[1])}"></td>`:`<td id="c${start+j}-${i}">${esc(i>1?v.toFixed(3):v)}</td>`).join('')+'</tr>').join('')+'</table></div><div id="res"></div>';
  $('out').innerHTML=h;results();
}
const num=v=>Number.isFinite(v)?+v.toFixed(6):'';
$('out').addEventListener('change',e=>{
  const t=e.target;if(!t.dataset.c)return;
  const n=+t.dataset.r,c=+t.dataset.c,v=rows[n].v;
  v[c]=t.value===''?NaN:+t.value;
  v[4]=v[2]-v[3];
  if(c!==7){const hr=v[4]-v[5]-v[6];if(Number.isFinite(hr)){v[7]=Math.round(hr*1e6)/1e6;$('out').querySelector(`input[data-r="${n}"][data-c="7"]`).value=v[7]}}
  v[8]=v[5]+v[6]+v[7];
  for(const i of [4,8])$(`c${n}-${i}`).textContent=Number.isFinite(v[i])?v[i].toFixed(3):'-';
  results();
});
function results(){
  const bad=[];
  rows.forEach(r=>{const empty=EDIT.filter(i=>!Number.isFinite(r.v[i]));
    if(empty.length)empty.forEach(i=>bad.push([r.row,r.v[1],HEADERS[i]+' is empty. Enter 0 if the value is zero.']));
    else check(r.v).forEach(([,t])=>bad.push([r.row,r.v[1],t]))});
  R=null;$('dl').disabled=true;
  const stop=t=>$('res').innerHTML=msg('bad',t);
  if(bad.length)return stop(`<b>Data not processed.</b> Correct these ${bad.length} errors in the table above.`)&&0,void($('res').innerHTML+=table(['Excel row','Item','What is wrong'],bad.slice(0,2000)));
  try{R=calculate(rows,+$('size').value)}catch(err){return stop(esc(err.message))}
  $('dl').disabled=false;
  let h=msg('ok',`All checks passed. Maximum depth ${R.max.toFixed(3)} m, ${R.intervals.length} intervals.`);
  R.intervals.forEach(([a,b],i)=>{h+=`<h2>Table ${i+1}: ${a.toFixed(2)} – ${b.toFixed(2)} m</h2>`+table(['Sr.No','Item','Soil','SR','HR'],rows.slice(page*PAGE,(page+1)*PAGE).map((r,j)=>fmt([r.v[0],r.v[1],...R.results[page*PAGE+j][i]])))});
  $('res').innerHTML=h;
}
$('dl').onclick=()=>XLSX.writeFile(buildWorkbook(rows,R),'Depth_Breakup_Output.xlsx');
