import {fiscalMonths} from './maintenance.js?v=20261214-1';
import {names,categories} from './sales-preview.js?v=mobile1';

// Numeric display values only. The transfer must never contain a workbook,
// contract row, price list, filename, HTML or user-supplied label.
const format='pkone-view-v1';
const check=ok=>{if(!ok)throw Error('PKONEのスマホ用ファイルを確認してください。');};
const number=value=>{
 if(value==null)return null;
 check(Number.isFinite(value)&&Math.abs(value)<1e12);
 return value;
};
function tuple(list,size){
 check(Array.isArray(list)&&list.length===size);
 return list;
}
const vector=(list,size)=>tuple(list,size).map(number);
const pack=cell=>[number(cell.value),cell.preview?1:0];
const unpack=cell=>{
 const [value,flag]=vector(cell,2);
 check(flag===0||flag===1);
 return {value,preview:!!flag};
};
const areaList=record=>record?['tochigi','koga'].flatMap(k=>[...record[k].amounts,...record[k].counts].map(number)):null;
function areas(list){
 if(list===null)return null;
 const a=vector(list,16);
 return {tochigi:{amounts:a.slice(0,4),counts:a.slice(4,8)},koga:{amounts:a.slice(8,12),counts:a.slice(12,16)}};
}
const optionRow=(values,marks)=>Array.from({length:6},(_,i)=>[values?.[i]===undefined?null:number(values[i]),values?.[i]===undefined?2:marks?.[i]?1:0]);
export function packMonth(row,record,view,preview){
 if(row.invalidMaintenance)throw Error(row.month+'月のメンテ内訳を確認してください。');
 return {
  totals:[row.actual,row.sales,row.maintenance,row.fresh,row.pt].map(number),
  areas:areaList(record),kpis:view.kpis.map(pack),
  source:view.confirmed?2:view.annualGroups?3:preview?1:0,
  missing:Boolean(preview?.missing?.length),
  different:Boolean(view.different),
  groups:view.groups.map(g=>[pack(g.count),pack(g.amount)]),
  staff:names.map(name=>{
   const r=view.reps[name];
   return [pack(r.net),pack(r.result),pack(r.fresh),pack(r.cancel),number(r.op)];
  }),
  options:[...names.map(n=>optionRow(view.ops.rows[n],view.opMarks[n])),optionRow(view.ops.total,view.totalMarks)]
 };
}
export function unpackMonth(month,item){
 const [actual,sales,maintenance,fresh,pt]=vector(item.totals,5);
 check([0,1,2,3].includes(item.source)&&typeof item.missing==='boolean'&&typeof item.different==='boolean');
 tuple(item.staff,names.length);
 tuple(item.options,names.length+1);
 tuple(item.groups,item.source===0?0:categories.length);
 const kpis=tuple(item.kpis,3).map(unpack);
 if(kpis[0].preview)check(sales===null);
 const groups=item.groups.map((pair,i)=>{
  const [count,amount]=tuple(pair,2);
  return {key:categories[i][0],label:categories[i][1],count:unpack(count),amount:unpack(amount)};
 });
 const reps={},ops={rows:{}},opMarks={};
 function option(i){
  const row=tuple(item.options[i],6);
  const values=row.map(cell=>{
   const [v,mark]=vector(cell,2);
   check([0,1,2].includes(mark));
   return mark===2?undefined:v;
  });
  return {values,marks:row.map(cell=>cell[1]===1)};
 }
 names.forEach((name,i)=>{
  const [net,result,fresh,cancel,op]=tuple(item.staff[i],5);
  reps[name]={net:unpack(net),result:unpack(result),fresh:unpack(fresh),cancel:unpack(cancel),op:number(op)};
  const {values,marks}=option(i);
  ops.rows[name]=values;opMarks[name]=marks;
 });
 const total=option(names.length);ops.total=total.values;
 const view={kpis,groups,reps,ops,opMarks,totalMarks:total.marks,confirmed:item.source===2,annualGroups:item.source===3,different:item.different};
 const preview=item.source===1||kpis.some(c=>c.preview)||groups.some(g=>g.amount.preview)||names.some(n=>reps[n].net.preview)
  ?{missing:item.missing?[true]:[],warning:kpis[0].value===null?'PCで営業単価とキャンセルを確認してから保存し直してください。':''}:null;
 return {row:{month,actual,sales,maintenance,fresh,pt},record:areas(item.areas),view,preview};
}
export function mobileFile(year,months,nextJune){
 if(!Object.keys(months).length)throw Error('この年度には書き出せる実績がありません。');
 return JSON.stringify({format,year,created:Date.now(),months,nextJune:areaList(nextJune)});
}
export function readMobile(text){
 try{
  check(typeof text==='string'&&text.length<=100000);
  const file=JSON.parse(text);
  check(file.format===format&&Number.isInteger(file.year)&&file.year>=2026&&file.year<=2099);
  check(Number.isSafeInteger(file.created)&&file.created>0&&file.created<1e14);
  check(file.months&&!Array.isArray(file.months));
  const present=fiscalMonths.filter(n=>Object.hasOwn(file.months,n));
  check(present.length&&present.length===Object.keys(file.months).length);
  const months=Object.fromEntries(present.map(n=>[n,unpackMonth(n,file.months[n])]));
  return {year:file.year,created:file.created,present,months,nextJune:areas(file.nextJune)};
 }catch{throw Error('ファイルを開けません。PCの「スマホ用に保存」で作ったJSONを選んでください。');}
}
export function needsConfirmation(prior,next){
 if(next.created<prior.created)return true;
 return prior.present.some(m=>{
  const prev=prior.months[m],current=next.months[m];
  if(!current||prev.view.confirmed&&!current.view.confirmed)return true;
  if(['actual','maintenance','sales'].some(key=>prev.row[key]!=null&&current.row[key]==null))return true;
  return prev.view.kpis.some((v,i)=>v.value!=null&&current.view.kpis[i].value==null);
 });
}
