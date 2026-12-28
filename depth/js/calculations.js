'use strict';
const HEADERS=['Sr.No','Item','GL','FL','Depth','SOIL','SR','HR','Total Depth'];
// whole micrometres avoid floating-point errors at interval boundaries
const U=v=>Math.round(v*1e6), TOL=500;
// lists [column, message] for every mismatch in a row
function check(v){
  const [,,gl,fl,depth,a,b,h,total]=v, m=x=>(x/1e6).toFixed(3), real=U(gl)-U(fl), sum=U(a)+U(b)+U(h), out=[];
  [a,b,h].forEach((x,k)=>{if(x<0)out.push([5+k,HEADERS[5+k]+' cannot be negative ('+x.toFixed(3)+').'])});
  if(Math.abs(U(depth)-real)>TOL)out.push([4,`Depth is ${m(U(depth))} but GL - FL = ${m(real)}.`]);
  if(Math.abs(U(total)-sum)>TOL)out.push([8,`Total Depth is ${m(U(total))} but SOIL + SR + HR = ${m(sum)}.`]);
  if(Math.abs(sum-real)>TOL)out.push([7,`Depth and Total Depth should be the same, but here they are not. Depth (GL - FL) = ${m(real)}, Total Depth (SOIL + SR + HR) = ${m(sum)}, difference ${m(sum-real)} m.`]);
  return out;
}
function calculate(rows,size){
  const s=U(size); if(!(s>0)) throw Error('Interval must be greater than 0.');
  const max=rows.reduce((m,r)=>Math.max(m,U(r.v[5])+U(r.v[6])+U(r.v[7])),0);
  const n=Math.ceil(max/s);
  if(n<1||n>200) throw Error('This gives '+n+' intervals (allowed 1 to 200). Check depths and interval size.');
  const intervals=Array.from({length:n},(_,i)=>[i*s/1e6,(i+1)*s/1e6]);
  const results=rows.map(r=>{
    const [a,b,c]=r.v.slice(5,8);
    let top=0;
    const layers=[a,b,c].map(x=>{const l=[top,top+U(x)];top=l[1];return l});
    const split=intervals.map((_,i)=>layers.map(([f,t])=>Math.max(0,Math.min(t,(i+1)*s)-Math.max(f,i*s))/1e6));
    [a,b,c].forEach((x,k)=>{if(Math.abs(split.reduce((q,p)=>q+U(p[k]),0)-U(x))>1)throw Error('Distribution check failed at row '+r.row)});
    return split;
  });
  return {max:max/1e6,intervals,results};
}
if(typeof module!=='undefined')module.exports={calculate,check,HEADERS};
