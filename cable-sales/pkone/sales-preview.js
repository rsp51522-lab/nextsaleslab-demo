import {calculation,localRates} from './sales-calc.js?v=closing2';
import {readAnnualOpDetails,resolveOpDetails,opDetailsRows} from './op-details.js?v=20261214-1';

export const names=['浅野','小林','西沢','遠藤'];
// Normalized 栃木PK columns, in the same order as the monthly 実績 sheet.
const services=[['AP','AQ','AR'],['BD'],['AS'],['BE'],['AX'],['AT']];
export const categories=[['shared','シェアド'],['existing','既存'],['tenant','店子'],['op','OP'],['fixed','固定費'],['cancel','キャンセル控除']];
const sum=values=>values.reduce((a,b)=>a+b,0);
const completeSum=values=>values.every(Number.isFinite)?sum(values):null;

// Read only ①. Never put preliminary figures in confirmedData or the annual model.
export function salesPreview(report,year,month,prices=localRates()){
 if(!report||report.sourceMonth!==month||report.calendarYear!==year+(month<6?1:0))return null;
 const known=Number.isFinite(report.cancel);
 const preview={
  counts:{gain:report.fresh,cancel:report.cancel,result:known?report.fresh-report.cancel:null},
  sales:{},reps:{},missing:[],warning:''
 };
 let bill;
 try{bill=calculation(report,prices);}
 catch{preview.warning='商品別の件数に誤りがあるため、速報の売上は表示できません。';}
 const priced=bill&&prices.length>0;
 if(bill){
  for(const [key,item] of Object.entries(bill.summary.byGroup)){
   preview.counts[key]=item.count;
   if(priced)preview.sales[key]=item.yen;
  }
  if(!priced)preview.warning='このブラウザに営業単価がありません。単価を登録するか、単価設定済みのPCで保存したスマホ用ファイルを開いてください。';
  else{
   preview.missing=bill.summary.missing;
   if(known){
    preview.sales.total=bill.summary.net;
    preview.sales.cancel=bill.summary.cancel;
   }
  }
 }
 if(!known)preview.warning+='キャンセル未取得のため、差引は表示できません。';
 const amount=(rows,rates)=>sum(rows.map(row=>sum(Object.entries(rates).map(([col,rate])=>(row[col]??0)*(rate??0)))));
 for(const name of names){
  const rep=report.reps[name];
  const entries=report.records.filter(row=>row.E===name);
  const cancelled=report.cancelRecords.filter(row=>row.D===name);
  const fresh=rep?.fresh??0,cancel=known?rep?.cancel??0:null;
  const details=services.map(cols=>completeSum(entries.flatMap(row=>cols.map(col=>row[col]??0))));
  const net=priced&&known?amount(entries,bill.pk.rates)-amount(cancelled,bill.cancel.rates):null;
  preview.reps[name]={fresh,cancel,result:known?fresh-cancel:null,op:rep?.op??0,details,net};
 }
 return preview;
}

function choose(input,estimate){
 if(Number.isFinite(input))return {value:input,preview:false};
 return {value:estimate,preview:Number.isFinite(estimate)};
}

// A phone with only ③ can still display the matching department column.
export function annualBreakdown(map,month){
 const index=[6,7,8,9,10,11,12,1,2,3,4,5].indexOf(month);
 const col=String.fromCharCode(69+index);
 const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'');
 if(index<0||!map||clean(map[col+'1'])!==month+'月')return null;
 const read=row=>{
  const raw=clean(map[col+row]);
  if(raw!==''&&Number.isSafeInteger(Number(raw)))return Number(raw);
 };
 const counts={},sales={};
 categories.forEach(([key,label],i)=>{
  const row=40+i,heading=clean(map['D'+row]);
  const expected=key==='cancel'?'キャンセル':label;
  if(heading===expected||(key==='fixed'&&heading==='他'))sales[key]=read(row);
  const cr=[79,80,81,82,null,77][i];
  if(cr&&clean(map['D'+cr])===expected)counts[key]=read(cr);
 });
 if(!Object.values(sales).some(Number.isFinite))return null;
 counts.result=read(75);counts.gain=read(76);
 const net=completeSum(categories.map(([key])=>key==='cancel'&&sales[key]!=null?-sales[key]:sales[key]));
 sales.total=read(15)??net;
 return {sales,counts};
}

export function salesDisplay({personal,confirmed:d,salesTotal,opDetails,preview,breakdown}){
 const reps={};
 for(const name of names){
  const source=preview?.reps[name],row=reps[name]={};
  for(const key of ['fresh','cancel','result']){
   row[key]=choose(personal?.rows[name]?.[key]??d?.repCounts?.[name]?.[key],source?.[key]);
  }
  const gross=d?.repSales?.[name];
  const net=d?.repNetSales?.[name]??(Number.isFinite(gross)?gross-(d.repCancel?.[name]?.sales??0):null);
  row.net=choose(net,source?.net);
  row.op=source?.op;
 }
 function total(key,field){
  const primary=personal&&completeSum(names.map(name=>personal.rows[name]?.[key]));
  if(Number.isFinite(primary))return choose(primary);
  if(!personal||!preview)return choose(d?.counts[field]??breakdown?.counts[field],preview?.counts[field]);
  const values=names.map(name=>reps[name][key]);
  const combined=completeSum(values.map(x=>x.value));
  return Number.isFinite(combined)?{value:combined,preview:values.some(x=>x.preview)}:choose(d?.counts[field],preview.counts[field]);
 }
 const kpis=[choose(salesTotal??d?.sales.total??breakdown?.sales.total,preview?.sales.total),total('result','result'),total('fresh','gain')];
 const groups=d||breakdown||preview?categories.map(([key,label])=>({
  key,label,count:choose(key==='fixed'?null:d?.counts[key]??breakdown?.counts[key],preview?.counts[key]),
  amount:choose(d?.sales[key]??breakdown?.sales[key],preview?.sales[key])
 })):[];
 // A null OP cell is an invalid entry. Only undefined means an empty slot.
 const opRows={},opMarks={};
 for(const name of names){
  opMarks[name]=[];
  opRows[name]=services.map((_,i)=>{
   const v=opDetails?.rows[name]?.[i];
   if(v!==undefined)return v;
   const count=preview?.reps[name].details[i];
   opMarks[name][i]=Number.isFinite(count);
   return count;
  });
 }
 const totalMarks=[];
 const opTotal=services.map((_,i)=>{
  const v=opDetails?.total[i];
  if(v!==undefined)return v;
  const values=names.map(n=>opRows[n][i]);
  totalMarks[i]=names.some(n=>opMarks[n][i]);
  return values.includes(null)?null:completeSum(values)??undefined;
 });
 return {kpis,groups,reps,ops:{rows:opRows,total:opTotal},opMarks,totalMarks};
}

export function salesMonth({personal,confirmed,annual,month,normalizeName,salesTotal,preview}){
 const opDetails=resolveOpDetails(readAnnualOpDetails(annual.sheets['営業']?.map,month,normalizeName),confirmed?.opDetails);
 const breakdown=confirmed?null:annualBreakdown(annual.sheets['部署売上']?.map,month);
 const view=salesDisplay({personal,confirmed,salesTotal,opDetails,preview,breakdown});
 const different=confirmed&&salesTotal!=null&&salesTotal!==confirmed.sales.total;
 return {...view,confirmed:Boolean(confirmed),annualGroups:Boolean(breakdown),different};
}

export function renderSalesView(options){
 const {$,yen,preview}=options;
 const view=options.view??salesMonth(options);
 const {confirmed,annualGroups}=view;
 const {kpis,groups,reps,ops,opMarks,totalMarks}=view;
 const count=v=>v+'件';
 const text=(cell,format,empty='未入力')=>Number.isFinite(cell.value)?format(cell.value):empty;
 const mark=(el,on)=>{
  el.classList.toggle('sales-preview-value',Boolean(on));
  if(on)el.title='① 営業速報';else el.removeAttribute('title');
 };
 ['#sales-kpi','#shared-kpi','#existing-kpi'].forEach((id,i)=>{
  const cell=kpis[i],target=$(id);
  target.textContent=text(cell,i?count:yen);
  mark(target,cell.preview);
 });
 function td(item,format=String,empty='未入力'){
  const content=text(item,format,empty);
  return item.preview?'<td class="sales-preview-value" title="① 営業速報">'+content+'</td>':'<td>'+content+'</td>';
 }
 $('#category-sales-label').textContent=confirmed?'確定売上':annualGroups?'売上（年間表）':preview?'速報売上':'売上';
 $('#sales-rows').innerHTML=groups.map(({key,label,count,amount})=>{
  const cancelled=key==='cancel',fixed=key==='fixed';
  return '<tr'+(cancelled?' class="cancel-row"':'')+'><th scope="row">'+label+'</th>'+
   td(count,String,fixed?'—':'未取得')+td(amount,n=>yen(cancelled?-n:n),annualGroups?'—':fixed?'②で入力':'未取得')+'</tr>';
 }).join('')||'<tr><td colspan="3">①営業実績管理表または②月次確定ファイルを選択してください。</td></tr>';
 $('#rep-sales-label').textContent=confirmed?'担当売上':preview?'担当売上（速報）':'担当売上';
 $('#reps').innerHTML=names.map(name=>{
  const x=reps[name];
  return '<tr><th scope="row">'+name+'</th>'+td(x.net,yen,'未取込')+td(x.result)+td(x.fresh)+td(x.cancel)+
   '<td>'+(x.op??'未取込')+'</td></tr>';
 }).join('');
 for(const row of $('#reps').rows){
  ['実績','戸建真水','キャンセル','OP件数'].forEach((label,i)=>row.cells[i+2].dataset.label=label);
 }
 $('#rep-source').textContent='個人件数は③年間、②月次確定、①営業速報の順に表示します。速報の実績は戸建真水からキャンセル真水を引いた件数です。OP件数は①の全オプションを含みます。';
 const body=$('#op-reps');
 body.innerHTML=opDetailsRows(ops);
 [...body.rows].forEach((row,i)=>{
  const flags=i===names.length?totalMarks:opMarks[names[i]];
  flags.forEach((on,j)=>mark(row.cells[j+1],on));
 });
 $('#op-source').textContent='③年間、②月次確定、①営業速報の順で、担当者と商品ごとに参照します。入力済みの0件も優先します。';
 $('#op-note').textContent='電話・電気・スマホ・カメラ・安心・NHKの6項目を表示します。ほかのオプションも含む担当者別OP件数とは合計が異なる場合があります。';
 const note=$('#sales-preview-note');
 note.hidden=!$('#sales-summary').querySelector('.sales-preview-value');
 const pricesUsed=kpis[0].preview||groups.some(g=>g.amount.preview)||names.some(n=>reps[n].net.preview);
 const details=['点線の数値は①の速報です。'];
 if(pricesUsed)details.push('固定費を含まず、キャンセルを控除しています。');
 if(pricesUsed&&preview?.missing.length)details.push('単価未設定分を除いています。');
 if(preview?.warning)details.push(preview.warning);
 $('#sales-preview-message').textContent=details.join('');
 return kpis;
}
