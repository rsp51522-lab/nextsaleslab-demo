const columns=['N','O','P','Q','R','S'];
const names=['浅野','小林','西沢','遠藤'];
export function readOpDetails(map,normalizeName){
 const source=map.J57==='電話'?['J','K','L','M','N','O']:columns;
 const counts=row=>source.map(col=>{
  const raw=map[`${col}${row}`];
  if(raw===undefined||raw===null||String(raw).trim()==='')return 0;
  const number=Number(raw);
  return Number.isFinite(number)&&number>=0&&Number.isInteger(number)?number:null;
 });
 const rows={};
 for(let row=59;row<=62;row++){
  const name=normalizeName(map[`B${row}`]);
  if(names.includes(name))rows[name]=counts(row);
 }
 const total=counts(58);
 source.forEach((col,i)=>{
  if(String(map[col+'58']??'').trim()!=='')return;
  const values=names.map(name=>rows[name]?.[i]);
  total[i]=values.every(Number.isFinite)?values.reduce((a,b)=>a+b,0):null;
 });
 return {rows,total};
}
export function opDetailsRows(data){
 const cells=values=>columns.map((_,i)=>`<td>${values?.[i]===undefined?'未取込':values[i]===null?'要確認':values[i]}</td>`).join('');
 return names.map(name=>`<tr><th scope="row">${name}</th>${cells(data?.rows[name])}</tr>`).join('')+`<tr class="op-total"><th scope="row">合計</th>${cells(data?.total)}</tr>`;
}

// Annual entries, including explicit zeroes, take priority over monthly cached values.
export function readAnnualOpDetails(map,month,normalizeName){
 if(!map)return null;
 const monthIndex=[6,7,8,9,10,11,12,1,2,3,4,5].indexOf(Number(month));
 if(monthIndex<0)return null;
 const col=String.fromCharCode(68+monthIndex),rows={};let entered=false;
 for(const [item,start] of [43,47,51,55,59,63].entries()){
  for(let row=start;row<start+4;row++){
   const name=normalizeName(map[`C${row}`]);if(!names.includes(name))continue;
   const values=rows[name]??=Array(6).fill(undefined),raw=map[`${col}${row}`];
   if(raw===undefined||raw===null||String(raw).trim()==='')continue;
   const number=Number(raw);entered=true;
   values[item]=Number.isFinite(number)&&number>=0&&Number.isInteger(number)?number:null;
  }
 }
 return entered?{rows}:null;
}
export function resolveOpDetails(annual,monthly){
 if(!annual)return monthly?{...monthly,source:'monthly'}:null;
 const rows={};let monthlyUsed=false;
 for(const name of names)rows[name]=columns.map((_,i)=>{
  const entered=annual.rows[name]?.[i];if(entered!==undefined)return entered;
  const fallback=monthly?.rows[name]?.[i];if(fallback!==undefined)monthlyUsed=true;
  return fallback;
 });
 const total=columns.map((_,i)=>{
  const counts=names.map(name=>rows[name][i]);
  if(counts.includes(null))return null;
  return counts.every(Number.isFinite)?counts.reduce((sum,value)=>sum+value,0):undefined;
 });
 return {rows,total,source:monthlyUsed?'mixed':'annual'};
}
