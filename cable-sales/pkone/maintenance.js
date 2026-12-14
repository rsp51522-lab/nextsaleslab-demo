export const fiscalMonths=[6,7,8,9,10,11,12,1,2,3,4,5];
export const yenPerPoint=4200;
const areas=[['tochigi','栃木',53,85],['koga','古河',59,90]];
const categories=['訪問','時間','延長','OP'];
const numberFormat=new Intl.NumberFormat('ja-JP',{maximumFractionDigits:2});
const sum=values=>values.reduce((total,n)=>total+n,0);
const points=amount=>'¥'+numberFormat.format(amount/yenPerPoint)+'pt';
const money=amount=>'¥'+numberFormat.format(amount);
function numeric(input){
 if(input==null||String(input).trim()==='')return null;
 return Number.isFinite(Number(input))?Number(input):NaN;
}

// Annual detail takes priority. Do not use zeroes cached in formula-only future columns.
export function maintenanceMonth(map,col,confirmed){
 const cell=row=>numeric(map?.[col+row]);
 const entered=areas.some(([, ,start])=>categories.some((_,i)=>cell(start+i)!=null));
 if(!entered&&!confirmed)return null;
 const record={};
 for(const [area,,start,countStart] of areas){
  const amounts=categories.map((_,i)=>entered?cell(start+i):confirmed.m[area][i]);
  const counts=categories.map((_,i)=>{
   const annual=entered?cell(countStart+i):null;
   return annual??confirmed?.counts[area][i]??null;
  });
  record[area]={amounts,counts};
 }
 return record;
}

export function combineMaintenance(months){
 const records=months.filter(Boolean);
 if(!records.length)return null;
 const result={total:0,months:records.length};
 for(const [area] of areas){
  const totals=field=>categories.map((_,i)=>{
   const values=records.map(row=>row[area][field][i]).filter(n=>n!==null);
   return values.length?sum(values):null;
  });
  const amounts=totals('amounts'),counts=totals('counts');
  const total=sum(amounts);
  result[area]={amounts,counts,total};
  result.total+=total;
 }
 return result;
}

export function maintenancePeriods(year,months,nextJune){
 const from=list=>list.map(n=>months[n]);
 const next=year+1;
 return [
  ['上期',year+'年7月〜12月',from([7,8,9,10,11,12])],
  ['下期',next+'年1月〜6月',[...from([1,2,3,4,5]),nextJune]],
  ['年間実績',year+'年6月〜'+next+'年5月',from(fiscalMonths)]
 ];
}

function shown(n,format){
 return n===null?'—':Number.isFinite(n)?format(n):'要確認';
}

function table(area,label,data,monthly){
 const rows=categories.map((name,i)=>{
  const count=data?.counts[i]??null,amount=data?.amounts[i]??null;
  const format=n=>numberFormat.format(area==='koga'&&i===2?Number(n.toFixed(1)):n);
  return '<tr><th scope="row">'+name+'</th><td>'+shown(count,format)+'</td><td>'+shown(amount,money)+'</td></tr>';
 }).join('');
 const id=monthly?' id="'+area+'-rows"':'';
 return '<div class="card"><h3>'+label+'</h3><div class="scroll"><table><thead><tr><th>区分</th><th>件数・時間</th><th>確定売上</th></tr></thead><tbody'+id+'>'+rows+
  '<tr class="pt-row"><th scope="row">PT</th><td colspan="2">'+shown(data?.total??null,points)+'</td></tr></tbody></table></div></div>';
}

export function maintenanceSection(title,period,items,monthly=false){
 const data=combineMaintenance(items);
 const coverage=monthly?'':(data?.months||0)+' / '+items.length+'か月集計';
 const kpi=(key,label,amount)=>'<div class="stat"><span>'+label+'</span><strong'+(monthly?' id="'+key+'-kpi"':'')+'>'+shown(amount??null,money)+'</strong></div>';
 return '<section class="maintenance-period"><h2>'+title+'<span>'+period+'</span></h2>'+
  (data?'<p class="coverage">'+coverage+'</p>':'<p class="coverage">この期間のメンテ実績は未入力です。</p>')+
  '<div class="grid kpi-grid">'+kpi('maintenance','メンテの合計売上',data?.total)+areas.map(([area,label])=>kpi(area,label,data?.[area].total)).join('')+'</div>'+
  '<div class="maintenance-details">'+areas.map(([area,label])=>table(area,label,data?.[area],monthly)).join('')+'</div></section>';
}
