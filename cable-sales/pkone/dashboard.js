import {combineMaintenance,yenPerPoint} from './maintenance.js?v=20261214-1';

export const monthlyTarget=4500000;
const finite=n=>Number.isFinite(n)?n:null;
const points=new Intl.NumberFormat('ja-JP',{maximumFractionDigits:2});

// Formula-only columns for future months contain zeroes in 部署売上 14–16.
// Evidence of activity in one department must not confirm the other one.
export function departmentMonth({dept,col,summary,maintenanceRecord,annualPt}){
 const read=row=>{
  const raw=dept?.[col+row];
  return String(raw??'').trim()===''?null:finite(Number(raw));
 };
 const annualSales=read(15);
 const enteredSales=Boolean(annualSales)||[40,41,42,43,44,45].some(r=>read(r)!==null);
 const sales=(enteredSales?annualSales:null)??summary?.sales??null;
 const detail=combineMaintenance([maintenanceRecord]);
 const invalidMaintenance=Boolean(detail&&!Number.isFinite(detail.total));
 const fallbackMaintenance=(read(16)||null)??summary?.maintenance??null;
 const maintenance=detail?finite(detail.total):fallbackMaintenance;
 // Use the same total and conversion as the maintenance view. An annual
 // points-only entry can still be shown when no amount is available.
 const fallbackPt=!invalidMaintenance&&annualPt>0?annualPt:null;
 const pt=maintenance===null?fallbackPt:maintenance/yenPerPoint;
 const annualFresh=read(75);
 const fresh=(enteredSales?annualFresh:annualFresh||null)??summary?.fresh??null;
 return {sales,maintenance,pt,fresh,invalidMaintenance};
}

// Display only. This never changes the confirmed data used for period totals or Excel.
export function selectedMonth(current,[salesKpi,resultKpi]){
 const sales=finite(salesKpi.value),maintenance=finite(current.maintenance);
 const fresh=finite(resultKpi.value)??finite(current.fresh);
 const pt=finite(current.pt);
 const invalidMaintenance=current.invalidMaintenance;
 const total=invalidMaintenance||(sales===null&&maintenance===null)?null:(sales??0)+(maintenance??0);
 const partial=total!==null&&(sales===null||maintenance===null);
 const provisional=total!==null&&(partial||salesKpi.preview);
 return {sales,maintenance,fresh,pt,total,partial,provisional,invalidMaintenance,
  salesPreview:salesKpi.preview,freshPreview:resultKpi.preview,
  progress:percent(total,monthlyTarget),
  difference:total===null?null:total-monthlyTarget};
}

export function renderSelectedMonth({$,yen,current,kpis,preview}){
 const v=selectedMonth(current,kpis),month=current.month;
 const put=(element,value,format,preliminary=false,invalid=false)=>{
  element.textContent=invalid?'要確認':value===null?'未入力':format(value);
  element.classList.toggle('sales-preview-value',Boolean(preliminary));
 };
 const label=v.salesPreview?'選択月の売上（速報）':v.partial?'選択月の売上（暫定）':'選択月の確定売上';
 $('#total-label').textContent=label;
 put($('#total'),v.total,yen,v.provisional,v.invalidMaintenance);
 put($('#sales-total'),v.sales,yen,v.salesPreview);
 put($('#maintenance-total'),v.maintenance,yen,false,v.invalidMaintenance);
 const info=[];
 if(v.salesPreview){
  info.push('営業速報はキャンセル控除後、固定費の入力前です。');
  if(preview?.missing?.length)info.push('単価未設定分を除いています。');
 }else if(v.freshPreview)info.push('営業真水実績に速報を含みます。');
 if(v.partial)info.push(v.maintenance===null?'メンテ売上が未入力のため、営業売上のみで集計しています。':'営業売上が未入力のため、メンテ売上のみで集計しています。');
 if(v.invalidMaintenance)info.push('メンテ売上の入力値を確認してください。');
 const note=$('#dashboard-note');
 note.textContent=info.join('');
 note.hidden=!info.length;
 drawGoal($,'goal',v.total,monthlyTarget,month+'月 目標達成率',yen,'450万円',v.provisional,v.invalidMaintenance);
 drawGoal($,'team-sales',v.sales,3250000,month+'月 営業売上',yen,'325万円',v.salesPreview);
 drawGoal($,'team-id',v.fresh,20*4,month+'月 真水実績',n=>n+' ID','80 ID',v.freshPreview);
 const ptText=n=>points.format(n)+' PT';
 const rows=[
  ['目標達成率',v.progress,n=>n+'%',v.provisional,v.invalidMaintenance],
  ['目標との差額',v.difference,n=>(n>=0?'+':'')+yen(n),v.provisional,v.invalidMaintenance],
  ['営業真水実績',v.fresh,n=>n+'件',v.freshPreview],
  ['メンテPT',v.pt,ptText,false,v.invalidMaintenance]
 ];
 const grid=$('#this-month-summary');
 grid.replaceChildren(...rows.map(([name,...args])=>{
  const card=document.createElement('div'),heading=document.createElement('span'),value=document.createElement('strong');
  heading.textContent=month+'月 '+name;
  put(value,...args);
  card.append(heading,value);
  return card;
 }));
 $('#maintenance-pt').textContent=v.pt===null?'':month+'月の合計　'+ptText(v.pt)+'　';
}

function percent(value,target){
 if(value===null)return null;
 const ratio=value/target;
 return ratio<1&&ratio>=0.995?Math.floor(ratio*1000)/10:Math.round(ratio*100);
}

function drawGoal($,id,value,target,title,format,targetLabel,preview,invalid=false){
 const part=key=>$('#'+id+'-'+key);
 const reached=value!==null&&value>=target;
 const color=reached?'#1468c3':'#dc3545';
 const filled=value===null?0:Math.min(100,Math.max(0,value/target*100));
 part('arc').setAttribute('stroke',color);
 part('arc').setAttribute('stroke-dasharray',filled+' 100');
 part('heading').textContent=title+(preview?'（速報）':'');
 const rate=part('rate');
 rate.textContent=invalid?'要確認':value===null?'未入力':percent(value,target)+'%';
 rate.style.color=value===null?'#61758b':color;
 rate.style.fontSize=rate.textContent.length>4?(id==='goal'?'24px':'18px'):'';
 const diff=value===null?null:value-target;
 const status=diff===null?'':diff===0?'目標達成':diff>0?format(diff)+' 超過':'あと '+format(-diff);
 part('caption').textContent='目標 '+targetLabel+(status?(id==='goal'?'　':'\n')+status:'');
}
