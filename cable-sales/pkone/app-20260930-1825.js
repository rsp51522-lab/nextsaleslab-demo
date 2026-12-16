import {checkPrices} from './sales-calc.js?v=closing2';
import {fiscalMonths,maintenanceMonth,maintenancePeriods,maintenanceSection} from './maintenance.js?v=20261214-1';
import {departmentMonth,monthlyTarget,renderSelectedMonth} from './dashboard.js?v=id1';
import {archiveStatus,backupFiles,readBackup,storeMissing} from './archive.js?v=20261214-1';
import {salesPreview,salesMonth,renderSalesView} from './sales-preview.js?v=mobile1';
import {packMonth,readMobile,mobileFile,needsConfirmation} from './mobile-view.js?v=mobile1';
import {readOpDetails} from './op-details.js?v=20261214-1';
import {parseXls} from '../parser.js';
import {snapshot,compareTochigi,departmentAmounts,differences,hasDepartmentData,identify,masterKey} from './inbox.js?v=closing2';
import {setupInbox} from './sync.js?v=closing2';
import {createMaster,generateMonths,digest} from './monthly.js?v=closing2';
import {validateTemplate} from './draft.js?v=closing2';
const $=s=>document.querySelector(s), yen=n=>new Intl.NumberFormat('ja-JP',{style:'currency',currency:'JPY',maximumFractionDigits:0}).format(n);
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const xml=s=>new DOMParser().parseFromString(s,'application/xml');
const serialize=x=>new XMLSerializer().serializeToString(x);
const files={sales:null,confirmed:null,annual:null};
const month=$('#month'),year=$('#year');
for(const n of fiscalMonths)month.add(new Option(`${n}月`,n));
for(let y=2026;y<=Math.max(2028,new Date().getFullYear()+1);y++)year.add(new Option(`${y}年度`,y));
let db,storedSummaries={},detailAvailable=false,hasMaintenance=false;
let busy=true,currentSnapshot=null,currentDraft=null;
let portable=null,exportView=null;
const phoneKey=y=>'pkone:phone:'+y;
const confirmationCache=new Map();
function storageKey(kind,n=Number(month.value),y=Number(year.value)){return `${y}:${n}:${kind}`;}
function openStore(){return new Promise((resolve,reject)=>{const req=indexedDB.open('pkone-monthly-v1',1);req.onupgradeneeded=()=>req.result.createObjectStore('items');req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error);});}
function readItem(key){return new Promise((resolve,reject)=>{const req=db.transaction('items','readonly').objectStore('items').get(key);req.onsuccess=()=>{const item=req.result;resolve(item?.kind==='pkone-file-bytes-v1'?new File([item.data],item.name,{type:item.type,lastModified:item.lastModified}):item);};req.onerror=()=>reject(req.error);});}
async function fileBytes(file){
 try{return await file.arrayBuffer();}
 catch(error){if(error.name==='NotFoundError'||error.name==='NotReadableError')throw Error(`「${file.name}」の保存内容を読み直せません。目次の「ファイルを選択」から同じファイルをもう一度選んでください。`);throw error;}
}
async function writeItem(key,value){
 // Safari can lose the backing file of a persisted File. Store owned bytes instead.
 const item=value instanceof Blob?{kind:'pkone-file-bytes-v1',name:value.name||'年間ファイル.xlsx',type:value.type,lastModified:value.lastModified||Date.now(),data:await fileBytes(value)}:value;
 return new Promise((resolve,reject)=>{const tx=db.transaction('items','readwrite');tx.objectStore('items').put(item,key);tx.oncomplete=()=>resolve();tx.onerror=()=>reject(tx.error);tx.onabort=()=>reject(tx.error||Error('保存が中断されました。'));});
}
function allKeys(){
 return new Promise((resolve,reject)=>{
  const req=db.transaction('items','readonly').objectStore('items').getAllKeys();
  req.onsuccess=()=>resolve(new Set(req.result));
  req.onerror=()=>reject(req.error);
 });
}
function fileLabel(key){$('#'+key+'-name').textContent=files[key]?.name||'未保管';}
function setBusy(state){
 busy=state;
 for(const el of document.querySelectorAll('#inbox input,#inbox button,#snapshot input,#snapshot button'))el.disabled=busy||!db;
 for(const el of document.querySelectorAll('#year,#month,#file-imports input,#archive input,#archive button'))el.disabled=busy||!db;
 $('#save').disabled=busy||!files.annual;
 for(const el of document.querySelectorAll('#transfer input,#transfer button'))el.disabled=busy||!db;
}
function message(text,style=''){
 $('#status').textContent=text;
 $('#status').className='notice '+style;
}
async function run(action){
 setBusy(true);
 try{await action();}
 catch(e){message(e.name==='QuotaExceededError'?'ブラウザの空き容量が不足しています。保管状況を確認してください。':e.message,'error');}
 finally{setBusy(false);}
}
async function getConfirmed(file,key){
 const cached=confirmationCache.get(key);
 if(cached&&cached.size===file.size&&cached.name===file.name&&cached.modified===file.lastModified)return cached.data;
 const data=confirmedData(await loadBook(file,['実績','栃木キャン','栃木PK']));
 confirmationCache.set(key,{size:file.size,name:file.name,modified:file.lastModified,data});
 return data;
}
async function loadSelection(){
 const fy=Number(year.value);
 const saved=await readItem(phoneKey(fy));
 portable=saved?.active?readMobile(saved.text):null;
 exportView=null;
 $('#toggle-view').hidden=!saved;
 $('#toggle-view').textContent=portable?'この端末の実績に戻る':'保存済みのスマホ用実績を見る';
 for(const id of ['file-imports','inbox','archive','save','export-mobile'])$('#'+id).hidden=!!portable;
 for(const option of month.options){
  const m=Number(option.value);
  const info=portable?.months[m];
  option.textContent=m+'月'+(portable?(!info?'　未入力':info.view.kpis[0].preview?'　速報':''):'');
 }
 if(portable){renderPortable(portable);return;}
 currentSnapshot=currentDraft=null;
 $('#draft').hidden=true;$('#estimate').hidden=true;
 $('#snapshot').hidden=$('#comparison').hidden=true;
 const n=Number(month.value),y=Number(year.value);
 message('保管状況を確認中…');
 $('#result').hidden=true;
 $('#empty-view').hidden=true;
 detailAvailable=false;hasMaintenance=false;
 const activeKeys=await allKeys();
 const archive=archiveStatus(y,activeKeys,n);
 $('#archive-label').textContent=archive.summary;
 $('#archive-months').innerHTML=archive.cells;
 setBusy(true);
 [files.sales,files.confirmed,files.annual]=await Promise.all([readItem(storageKey('sales')),readItem(storageKey('confirmed')),readItem(y+':annual')]);
 for(const k of Object.keys(files))fileLabel(k);
 const warnings=[];
 let annual={sheets:{}};
 if(files.annual){
  try{annual=await loadBook(files.annual,['部署売上','営業','メンテ']);}
  catch(e){warnings.push('③年間ファイルを確認してください。'+e.message);}
 }
 const map=annual.sheets['部署売上']?.map;
 const months={};storedSummaries={};
 async function readMonth(m,fy,dept){
  const key=storageKey('confirmed',m,fy);
  let d;
  if(activeKeys.has(key)){
   try{d=await getConfirmed(fy===y&&m===n?files.confirmed:await readItem(key),key);}
   catch(e){warnings.push((m<6?fy+1:fy)+'年'+m+'月の②を確認してください。'+e.message);}
  }
  if(fy===y&&d)storedSummaries[m]={overall:d.overall,sales:d.sales.total,maintenance:d.m.total,fresh:d.counts.result,data:d};
  return maintenanceMonth(dept,monthCol(m,69),d);
 }
 for(const m of fiscalMonths)months[m]=await readMonth(m,y,map);
 // The maintenance second half ends one month beyond this fiscal workbook.
 let nextMap;
 if(activeKeys.has((y+1)+':annual')){
  try{nextMap=(await loadBook(await readItem((y+1)+':annual'),['部署売上'])).sheets['部署売上']?.map;}
  catch(e){warnings.push((y+1)+'年度の年間ファイルを確認してください。'+e.message);}
 }
 const nextJune=await readMonth(6,y+1,nextMap);
 let sales=null;
 if(files.sales){
  try{sales=await parseReport(files.sales);}
  catch(e){warnings.push(e.message);}
 }
 const confirmed=storedSummaries[n]?.data;
 currentSnapshot=sales;
 const monthFiles=await generateMonths({fy:y,months:fiscalMonths,keys:activeKeys,readItem,writeItem,loadBook,parseReport});
 currentDraft=monthFiles.generated.get(n)||null;
 renderMonthly(monthFiles,activeKeys,sales,n,y);
 renderInbox(sales,confirmed,map,monthCol(n,69));
 const link=await readItem(storageKey('confirmed')+':linked');
 const linked=confirmed&&files.confirmed&&link&&link===await digest(files.confirmed);
 const badge=$('#link-state');
 badge.textContent=linked?(map&&!differences(confirmed,map,monthCol(n,69)).length?'② 登録済み　③ 年間表に反映済み':map?'②と③の差額を確認してください。':'③ 年間ファイルを登録してください。'):'';
 badge.hidden=!linked;
 exportView=async()=>{
  const packed={};
  for(const row of chartData(annual,months)){
   const m=row.month;
   const report=m===n?sales:activeKeys.has(storageKey('sales',m,y))?await parseReport(await readItem(storageKey('sales',m,y))):null;
   const preview=salesPreview(report,y,m);
   const personal=annualRepCounts(annual,m);
   const d=storedSummaries[m]?.data;
   if(!personal&&!d&&!preview&&!months[m]&&[row.actual,row.sales,row.maintenance,row.pt].every(v=>v==null))continue;
   const view=salesMonth({personal,confirmed:d,annual,month:m,normalizeName:repName,salesTotal:row.sales,preview});
   packed[m]=packMonth(row,months[m],view,preview);
  }
  return mobileFile(y,packed,nextJune);
 };
 render(annual,months,nextJune,sales,confirmed,warnings);
}
async function initialize(){
 setBusy(true);
 await run(async()=>{
  db=await openStore();
  const selected=await readItem('selection');
  const now=new Date(),lastMonth=now.getMonth()||12;
  const fy=now.getFullYear()-(lastMonth===12||lastMonth<6?1:0);
  year.value=String(selected?.year||Math.max(2026,fy));
  month.value=String(selected?.month||lastMonth);
  await loadSelection();
  if(!portable&&new URLSearchParams(location.search).get('mobile')==='1')$('#transfer').open=true;
 });
 if(db)setupInbox({db,year,month,run,readItem,writeItem,validate,loadBook,parseReport,active:()=>busy||!!portable,
  refresh:async()=>{confirmationCache.clear();files.annual=await readItem(year.value+':annual');await refreshAfterImport();}});
}

function monthCol(n,base){return String.fromCharCode(base+fiscalMonths.indexOf(Number(n)));}
function value(map,ref){return Number(map[ref])||0;}
function repName(name){const raw=String(name||'').replace(/\s+/g,'');return ['浅野','小林','西沢','遠藤'].find(n=>raw===n||raw.startsWith(n)&&/^[ァ-ヶーぁ-ゖ]+$/.test(raw.slice(n.length)))||raw;}
async function loadBook(file,only){
 const zip=await JSZip.loadAsync(await fileBytes(file));
 const book=xml(await zip.file('xl/workbook.xml').async('string'));
 const rel=xml(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
 const relMap=Object.fromEntries([...rel.getElementsByTagName('Relationship')].map(x=>[x.getAttribute('Id'),x.getAttribute('Target')]));
 const shared=zip.file('xl/sharedStrings.xml')?xml(await zip.file('xl/sharedStrings.xml').async('string')):null;
 const strings=shared?[...shared.getElementsByTagNameNS(ns,'si')].map(x=>[...x.getElementsByTagNameNS(ns,'t')].filter(t=>t.parentNode.localName!=='rPh').map(t=>t.textContent).join('')):[];
 const sheets={};for(const s of book.getElementsByTagNameNS(ns,'sheet')){
  if(only&&!only.includes(s.getAttribute('name')))continue;
  const target=relMap[s.getAttribute('r:id')||s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')];
  if(!target)continue;
  const path=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
  const entry=zip.file(path);if(!entry)continue;
  const doc=xml(await entry.async('string')), map={};
  if(doc.getElementsByTagName('parsererror').length)throw Error('Excelのシートを読み込めません。');
  for(const c of doc.getElementsByTagNameNS(ns,'c')){
   const v=c.getElementsByTagNameNS(ns,'v')[0], inline=c.getElementsByTagNameNS(ns,'is')[0];
   map[c.getAttribute('r')]=c.getAttribute('t')==='s'?strings[Number(v?.textContent)]:inline?inline.textContent:v?.textContent??'';
  }
  sheets[s.getAttribute('name')]={path,doc,map};
 }
 return {zip,book,sheets};
}
async function parseReport(file){
 return snapshot(parseXls(await fileBytes(file)),repName,file.name);
}
function tableRow(target,values){
 const tr=document.createElement('tr');
 for(const [i,v] of values.entries()){
  const cell=document.createElement(i?'td':'th');cell.textContent=String(v);tr.append(cell);
 }
 $(target).append(tr);
}
function renderInbox(sales,confirmed,map,col){
 $('#snapshot').hidden=!sales;
 $('#draft').hidden=!currentDraft;
 if(sales){
  $('#snapshot-title').textContent=sales.calendarYear+'年'+sales.sourceMonth+'月　営業速報';
  $('#report-date').textContent='最終契約日 '+sales.sourceMonth+'月'+sales.lastDay+'日';
  $('#snapshot-metrics').replaceChildren();
  const net=sales.cancel===null?null:sales.fresh-sales.cancel;
  for(const [label,value] of [['契約',sales.rows],['戸建真水',sales.fresh],['キャンセル真水',sales.cancel],['差引',net]]){
   const item=document.createElement('span'),amount=document.createElement('strong');
   amount.textContent=value===null?'未取得':value+'件';item.append(label,amount);$('#snapshot-metrics').append(item);
  }
  $('#snapshot-rows').replaceChildren();
  for(const [name,r] of Object.entries(sales.reps)){
   tableRow('#snapshot-rows',[name,r.rows,r.fresh,sales.cancel===null?'—':r.cancel,sales.cancel===null?'—':r.fresh-r.cancel]);
  }
  $('#contract-rows').replaceChildren();
  const date=serial=>{
   if(!Number.isFinite(serial))return '—';
   const d=new Date(Date.UTC(1899,11,30)+Math.floor(serial)*86400000);
   return (d.getUTCMonth()+1)+'月'+d.getUTCDate()+'日';
  };
  for(const [i,row] of sales.records.entries()){
   const items=Object.entries(row).filter(([k,v])=>(k.length>1||k>'J')&&v).map(([k,v])=>k+'×'+v);
   tableRow('#contract-rows',[i+6,date(row.B),date(row.C),repName(row.E),row.J||'—',items.join('、')||'—']);
  }
  const result=confirmed&&compareTochigi(sales.records,confirmed.pk);
  $('#snapshot-match').textContent=(result?
   '確定表「栃木PK」'+result.count+'件中、速報と契約日・担当・名前・住所が一致 '+result.matched+'件。速報のみ '+result.missing+'件、確定表のみ '+result.extra+'件。':
   '月次未確定。速報は年間の確定売上に含みません。');
 }
 const gaps=differences(confirmed,map,col);
 $('#comparison').hidden=!gaps.length;
 $('#comparison-rows').replaceChildren();
 if(gaps.length){
  const total=gaps.find(x=>x.label==='合計');
  const diff=v=>v==null?'未入力':(v>0?'+':'')+yen(v);
  $('#comparison-title').textContent='月次と年間の差額'+(total?'　'+diff(total.annual==null?null:total.annual-total.monthly):'　合計は一致')+'　②を再登録すると反映';
  for(const x of gaps)tableRow('#comparison-rows',[x.label,x.ref,yen(x.monthly),x.annual==null?'未入力':yen(x.annual),diff(x.annual==null?null:x.annual-x.monthly)]);
 }
}
function renderMonthly({generated,errors,common},keys,sales,n,y){
 const local=keys.has(storageKey('template'));
 const period=(n<6?y+1:y)+'年'+n+'月';
 const source=$('#source-state'),state=$('#monthly-state'),note=$('#monthly-note');
 source.textContent=period+'　'+(sales?sales.rows+'件を保管済み':files.sales?'読み取りエラー':'受信待ち');
 source.classList.toggle('ready',Boolean(sales));
 $('#master-action').textContent=common?'共通書式を変更':'確定.xlsx を書式登録';
 $('#use-master').hidden=!local||!common;
 state.classList.toggle('ready',Boolean(currentDraft||files.confirmed));
 const fallback=local?'当月専用のひな形':common?'共通書式':'書式未登録';
 state.textContent=currentDraft?'営業 '+currentDraft.rows+'件　'+(currentDraft.summary.missing.length?'単価要確認':'計算済み'):files.confirmed?'確認済みの②を保管中':
  errors.has(n)?'作成できませんでした':!common&&!local?'共通書式の登録待ち':fallback+'　①待ち';
 $('#draft').hidden=!currentDraft;
 if(currentDraft&&!files.confirmed)$('#confirmed-name').textContent='確定.xlsx（自動作成・確認待ち）';
 if(currentDraft){
  const info=currentDraft.summary;
  $('#estimate').hidden=false;
  $('#estimate-values').replaceChildren();
  for(const [k,v] of [['シェアド',info.byGroup.shared.yen],['既存',info.byGroup.existing.yen],['店子',info.byGroup.tenant.yen],['OP（電話等含む）',info.byGroup.op.yen],['キャンセル控除',-info.cancel],[info.missing.length?'差引（単価未設定分を除く）':'営業差引',info.net]]){
   const item=document.createElement('span'),amount=document.createElement('strong');
   amount.textContent=yen(v);item.append(k,amount);$('#estimate-values').append(item);
  }
  $('#draft').textContent=n+'月の確定ファイルを作成';
  $('#estimate-title').textContent=period+'　営業の自動計算（固定費・メンテ入力前）';
  note.textContent='Excelで単価・固定費・メンテを確認して保存し、左の②から再登録してください。③の「部署売上」は同じ月の入力済み項目も更新します。'+
   (files.confirmed?'再登録するまで保管中の②を維持します。':'');
 }else if(!common&&!local){
  note.textContent='初回のみ、お手元の「確定.xlsx」を共通書式に登録してください。元の明細を除いたコピーを使い、①が届くたびに新しい月次ファイルを作成します。';
 }else note.textContent='営業実績管理表が届いた月ごとに、栃木PKへ転記した「確定.xlsx」をこのブラウザに保管します。';
 if(errors.has(n))note.textContent='';
 if(errors.size)note.textContent+=' '+[...errors].map(([m,msg])=>m+'月の自動作成　'+msg).join('　');
 note.classList.toggle('problem',errors.size>0);
 const warning=$('#formula-warning');
 const info=currentDraft?.summary;
 const notes=[...(info?.notes||[]),...(currentDraft?.notes||[])];
 if(info?.missing.length)notes.unshift('単価要確認　'+info.missing.map(x=>x.name+' '+x.count+'件（'+x.ref+'）').join('、')+'。単価を入力してください。無償は0円です。');
 warning.hidden=!notes.length;
 warning.textContent=notes.join('　');
 for(const button of document.querySelectorAll('#archive-months button')){
  const m=Number(button.dataset.month);
  if(generated.has(m)&&!keys.has(storageKey('confirmed',m,y)))button.querySelector('span').textContent='②確認待ち';
 }
 const count=[...generated.keys()].filter(m=>!keys.has(storageKey('confirmed',m,y))).length;
 if(count)$('#archive-label').textContent+='　確認待ち '+count+'か月';
}

$('#choose-master').onchange=e=>{
 const file=e.target.files[0];e.target.value='';
 if(!file)return;
 run(async()=>{
  message('共通書式を準備しています…');
  const clean=await createMaster(file,loadBook);
  await writeItem(masterKey,clean);
  await loadSelection();
 });
};
$('#choose-template').onchange=e=>{
 const file=e.target.files[0];e.target.value='';
 if(!file||!currentSnapshot)return;
 run(async()=>{
  const when=identify(file.name);
  if(when?.kind!=='template'||when.month!==Number(month.value)||when.year!==Number(year.value))throw Error('当月の空の書式を「'+currentSnapshot.calendarYear+'.'+month.value+'月ひな形.xlsx」の名前で選択してください。共通書式は上の登録ボタンから選択できます。');
  validateTemplate(await loadBook(file,['栃木PK','栃木キャン','実績']));
  await writeItem(storageKey('template'),file);
  await loadSelection();
 });
};
$('#use-master').onclick=()=>run(async()=>{
 const key=storageKey('template');
 await new Promise((resolve,reject)=>{
  const tx=db.transaction('items','readwrite');
  tx.objectStore('items').delete(key);
  tx.oncomplete=resolve;tx.onabort=()=>reject(tx.error);
 });
 await loadSelection();
});
$('#draft').onclick=()=>{
 if(currentDraft)download(new Blob([currentDraft.data],{type:currentDraft.type}),currentDraft.name);
};
function confirmedData(book){const s=book.sheets['実績']?.map;if(!s)throw Error('確定ファイルに「実績」シートがありません。');
 const g=(ref)=>value(s,ref);
 const sales={shared:g('D30'),existing:g('D31'),tenant:g('D32'),op:g('D33'),fixed:g('D34'),cancel:g('D35'),total:g('D13')};
 const m={tochigi:[g('E48'),g('E49'),g('E50'),g('E51')],koga:[g('F48'),g('F49'),g('F50'),g('F51')],total:g('D14')};
 const counts={result:g('G26'),gain:g('G28'),cancel:g('G35'),shared:g('G30'),existing:g('G31'),tenant:g('G32'),op:g('G33'),tochigi:[g('H48'),g('H49'),g('H50'),g('H51')],koga:[g('I48'),g('I49'),g('I50'),g('I51')]};
 if(!Number.isFinite(sales.total)||!Number.isFinite(m.total)||Math.abs(sales.shared+sales.existing+sales.tenant+sales.op+sales.fixed-sales.cancel-sales.total)>1||Math.abs([...m.tochigi,...m.koga].reduce((a,b)=>a+b,0)-m.total)>1)throw Error('確定ファイルの営業・メンテ内訳が合計と一致しません。');
 const cancelSheet=book.sheets['栃木キャン']?.map,pk=book.sheets['栃木PK']?.map;
 if(!cancelSheet||!pk)throw Error('確定ファイルに栃木キャンまたは栃木PKがありません。');
 const repCancel={};for(let r=61;r<=65;r++)if(['浅野','小林','西沢','遠藤'].includes(repName(cancelSheet[`B${r}`])))repCancel[repName(cancelSheet[`B${r}`])]={fresh:value(cancelSheet,`G${r}`),sales:value(cancelSheet,`H${r}`)};
 if(Object.values(repCancel).reduce((a,x)=>a+x.sales,0)!==sales.cancel)throw Error('キャンセル担当別の合計が一致しません。');
 const repSales={};for(let r=180;r<=183;r++){const name=repName(pk[`C${r}`]);if(['浅野','小林','西沢','遠藤'].includes(name))repSales[name]=value(pk,`J${r}`);}
 const repNetSales={};for(let r=59;r<=62;r++){
  const name=repName(s[`B${r}`]);if(!['浅野','小林','西沢','遠藤'].includes(name))continue;
  const net=s[`C${r}`],gross=s[`D${r}`];
  if(net!==undefined&&String(net).trim()!==''&&Number.isFinite(Number(net)))repNetSales[name]=Number(net);
  if(gross!==undefined&&String(gross).trim()!==''&&Number.isFinite(Number(gross)))repSales[name]=Number(gross)+value(s,`E${r}`);
 }
 const repCounts={};let repCountsError='';
 const cancelColumn=['I','K'].find(col=>String(s[`${col}57`]||'').replace(/\s+/g,'').startsWith('キャン'));
 try{
 if(!cancelColumn)throw Error('確定ファイルの担当者別キャンセル列が見つかりません。');
 for(let r=59;r<=62;r++){
  const name=repName(s[`B${r}`]);if(!name)continue;
  const refs=[`G${r}`,`H${r}`,`${cancelColumn}${r}`];
  if(refs.some(ref=>s[ref]===undefined||s[ref]===null||String(s[ref]).trim()===''||!Number.isFinite(Number(s[ref]))))throw Error('確定ファイルの担当者別真水に数値がありません。');
  const [result,fresh,cancel]=refs.map(g);
  if(fresh-cancel!==result)throw Error('確定ファイルの担当者別真水と実績が一致しません。');
  repCounts[name]={result,fresh,cancel};
 }
 if(!Object.keys(repCounts).length||Object.values(repCounts).reduce((sum,x)=>sum+x.fresh,0)!==counts.gain||Object.values(repCounts).reduce((sum,x)=>sum+x.result,0)!==counts.result||Object.values(repCounts).reduce((sum,x)=>sum+x.cancel,0)!==counts.cancel)throw Error('確定ファイルの担当者別真水と合計が一致しません。');
 }catch(error){repCountsError=error.message;}
 const mobile=String(s.P57||'').startsWith('スマ')&&[59,60,61,62].some(r=>String(s['P'+r]??'').trim())?[59,60,61,62].reduce((a,r)=>a+g('P'+r),0):null;
 return {pk,sales,m,counts,mobile,overall:g('D9'),repCancel,repSales,repNetSales,repCounts,repCountsError,opDetails:readOpDetails(s,repName)};
}
function checkedConfirmation(book){
 const d=confirmedData(book),s=book.sheets['実績'].map;
 const required=['D9','D13','D14','D30','D31','D32','D33','D34','D35','G26','G28','G30','G31','G32','G33','G35',
  ...['E','F'].flatMap(c=>[48,49,50,51].map(r=>c+r))];
 const missing=required.find(ref=>!String(s[ref]??'').trim()||!Number.isFinite(Number(s[ref])));
 if(missing)throw Error('実績 '+missing+' の計算結果がありません。Excelで再計算して保存してください。');
 if(d.counts.result!==d.counts.gain-d.counts.cancel)throw Error('獲得とキャンセルの差が実績と一致しません。');
 return d;
}
function setCell(sheet,ref,n){
 const doc=sheet.doc,data=doc.getElementsByTagNameNS(ns,'sheetData')[0];if(!data)throw Error('Excelのシート構造を読み取れません。');
 const rowNum=Number(ref.match(/\d+/)[0]);let row=[...data.getElementsByTagNameNS(ns,'row')].find(x=>Number(x.getAttribute('r'))===rowNum);
 if(!row){row=doc.createElementNS(ns,'row');row.setAttribute('r',rowNum);const next=[...data.children].find(x=>x.localName==='row'&&Number(x.getAttribute('r'))>rowNum);data.insertBefore(row,next||null);}
 let cell=[...row.children].find(x=>x.localName==='c'&&x.getAttribute('r')===ref);
 if(!cell){cell=doc.createElementNS(ns,'c');cell.setAttribute('r',ref);const next=[...row.children].find(x=>x.localName==='c'&&columnIndex(x.getAttribute('r'))>columnIndex(ref));row.insertBefore(cell,next||null);}
 cell.removeAttribute('t');for(const child of [...cell.children])if(child.localName==='f'||child.localName==='v'||child.localName==='is')cell.removeChild(child);
 const v=doc.createElementNS(ns,'v');v.textContent=String(n);cell.appendChild(v);
}
function setFormulaCache(sheet,ref,n){const cell=sheet.doc.querySelector('c[r="'+ref+'"]');if(!cell||![...cell.children].some(x=>x.localName==='f'))return false;let v=[...cell.children].find(x=>x.localName==='v');if(!v){v=sheet.doc.createElementNS(ns,'v');cell.appendChild(v);}v.textContent=String(n);return true;}
function columnIndex(ref){return [...ref.match(/^[A-Z]+/)[0]].reduce((a,c)=>a*26+c.charCodeAt(0)-64,0);}
function annualRepCounts(book,n){
 const s=book.sheets['営業']?.map;if(!s)return null;
 const col=monthCol(n,68),names=['浅野','小林','西沢','遠藤'];
 const number=ref=>{const raw=s[ref];return raw!==undefined&&raw!==null&&String(raw).trim()!==''&&Number.isFinite(Number(raw))?Number(raw):null;};
 const rowFor=(name,start)=>[0,1,2,3].map(i=>start+i).find(r=>repName(s[`C${r}`])===name);
 const refs=names.map(name=>({name,result:rowFor(name,9),fresh:rowFor(name,13),cancel:rowFor(name,21)}));
 // Empty future-month formula caches do not mean that personal results were entered.
 if(!refs.some(r=>r.fresh&&number(`${col}${r.fresh}`)!==null||r.result&&number(`${col}${r.result}`)>0||r.cancel&&number(`${col}${r.cancel}`)>0))return null;
 const rows={},warnings=[];
 for(const r of refs){
  const result=r.result?number(`${col}${r.result}`):null,fresh=r.fresh?number(`${col}${r.fresh}`):null;
  const cancel=r.cancel?(number(`${col}${r.cancel}`)??(result!==null||fresh!==null?0:null)):null;
  rows[r.name]={result,fresh,cancel};
  if(result===null||fresh===null||cancel===null)warnings.push(`年間ファイルの${r.name}の個人実績に未入力の項目があります。`);
  else if(fresh-cancel!==result)warnings.push(`年間ファイルで${r.name}の獲得−キャンセルと実績が一致しません。入力値をそのまま表示しています。`);
 }
 return {rows,warnings};
}
function repTotal(personal,key){const values=Object.values(personal.rows).map(x=>x[key]);return values.every(Number.isFinite)?values.reduce((a,b)=>a+b,0):null;}
function sizeViewSummary(){
 for(const id of ['dashboard-summary','sales-summary']){
  const summary=$(`#${id}`);if(!summary||summary.closest('.view').hidden)continue;
  const top=summary.getBoundingClientRect().top+window.scrollY;
  summary.style.setProperty('--summary-min-height',`${Math.max(0,window.innerHeight-top+32)}px`);
 }
}
function showView(){
 const view=location.hash==='#sales'?'sales-view':location.hash==='#maintenance'?'maintenance':'dashboard';
 for(const id of ['dashboard','sales-view','maintenance'])$(`#${id}`).hidden=id!==view||(view==='sales-view'&&!detailAvailable)||(view==='maintenance'&&!hasMaintenance);
 $('#empty-view').hidden=view==='dashboard'||(view==='maintenance'?hasMaintenance:detailAvailable);
 $('#empty-view').textContent=portable?'スマホ用ファイルにこの月の実績はありません。新しいファイルは「スマホ用を開く」から読み込めます。':'この月の実績がこのブラウザにありません。PCから移す場合は「スマホ用を開く」を選んでください。';
 $('#sales-help').hidden=view!=='sales-view'||!detailAvailable;
 if(!$('#result').hidden){window.scrollTo({top:0,behavior:'auto'});if(view!=='maintenance')requestAnimationFrame(sizeViewSummary);}
}
function ensureDashboardCharts(){
 const dashboard=$('#dashboard');
 if(!dashboard)throw Error('ダッシュボードの表示領域が見つかりません。ページを再読み込みしてください。');
 if(!$('#this-month-summary')){
  const summary=document.createElement('div');summary.id='this-month-summary';summary.className='this-month';
  summary.style.cssText='display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;margin:16px 0';
  const style=document.createElement('style');style.textContent='.this-month>div{background:#fff;border:1px solid #c5d7e5;border-radius:12px;padding:14px}.this-month span{display:block;color:#58758e;font-size:13px}.this-month strong{display:block;color:#111;font-size:20px;margin-top:5px}';dashboard.append(style);
  (dashboard.querySelector('.progress-layout')||dashboard.firstElementChild).before(summary);
 }
 const oldDepartment=$('#department-chart');if(oldDepartment)oldDepartment.closest('.card')?.remove();
 const heading=$('#monthly-progress')?.closest('.card')?.querySelector('h3');if(heading)heading.textContent='全体売上・営業・メンテの月別推移';
 const missing=[['fresh-chart','営業の月別真水実績'],['pt-chart','メンテの月別PT']].filter(([id])=>!$(`#${id}`));
 if(missing.length){
  const stack=dashboard.querySelector('.progress-layout .chart-stack')||document.createElement('div');stack.className='chart-stack';
  for(const [id,title] of missing){const card=document.createElement('div');card.className='card';card.innerHTML=`<h3>${title}</h3><div id="${id}"></div>${id==='pt-chart'&&!$('#pt-note')?'<p id="pt-note" class="sub"></p>':''}`;stack.append(card);}
  if(!stack.isConnected)(dashboard.querySelector('.progress-layout')||dashboard).append(stack);
 }
 if(!$('#pt-note')){const note=document.createElement('p');note.id='pt-note';note.className='sub';$('#pt-chart').after(note);}
}
function chartData(annual,months){
 const dept=annual.sheets['部署売上']?.map||{},maint=annual.sheets['メンテ']?.map||{};
 return fiscalMonths.map(m=>{
  const col=monthCol(m,69),mc=monthCol(m,68),summary=storedSummaries[m];
  const figures=departmentMonth({dept,col,summary,maintenanceRecord:months[m],annualPt:value(maint,mc+'14')});
  const personal=annualRepCounts(annual,m);
  if(personal)figures.fresh=repTotal(personal,'result');
  // Keep period totals tied to the confirmed files, independent of the selected month's preview.
  const actual=hasDepartmentData(dept,col)?value(dept,col+'14'):summary?.overall??null;
  return {month:m,actual,...figures};
 });
}
function barChart(data,series,unit){
 const width=480,height=210,left=44,right=12,top=22,bottom=34;
 const maxValue=Math.max(1,...data.flatMap(item=>series.map(s=>item[s.key]||0)));
 const max=Math.ceil(maxValue*1.15/(unit==='円'?1000000:20))*(unit==='円'?1000000:20);
 const x=i=>left+i*(width-left-right)/12+(width-left-right)/24;
 const y=v=>height-bottom-v/max*(height-top-bottom),group=(width-left-right)/12,bar=Math.min(23,(group-10)/series.length);
 const format=v=>unit==='円'?`${Math.round(v/10000)}万`:Number(v.toFixed(1)).toLocaleString('ja-JP');
 const guide=[0,max/2,max].map(v=>`<line x1="${left}" y1="${y(v)}" x2="${width-right}" y2="${y(v)}" stroke="#dce7ef"/><text x="${left-7}" y="${y(v)+4}" text-anchor="end" fill="#58758e" font-size="16">${format(v)}</text>`).join('');
 const bars=data.flatMap((item,i)=>series.map((s,j)=>{const v=item[s.key];if(v===null)return '';const bx=x(i)+(j-(series.length-1)/2)*bar,by=y(v),h=Math.max(0,height-bottom-by);return `<rect x="${bx-bar/2}" y="${by}" width="${bar-2}" height="${h}" rx="3" fill="${s.color}"><title>${item.month}月 ${s.name} ${unit==='円'?yen(v):format(v)+unit}</title></rect>`;})).join('');
 const labels=data.map((item,i)=>`<text x="${x(i)}" y="${height-12}" text-anchor="middle" fill="#42627d" font-size="16">${item.month}月</text>`).join('');
 const legend=series.map(s=>`<span><i style="background:${s.color}"></i>${s.name}</span>`).join('');
 return `<svg class="line-chart" viewBox="0 0 ${width} ${height}" role="img" aria-label="${series.map(s=>s.name).join('・')}の月別縦棒グラフ">${guide}${bars}${labels}</svg><div class="chart-legend">${legend}</div>`;
}
function renderProgress(data){
 ensureDashboardCharts();
 const max=Math.ceil(Math.max(monthlyTarget,...data.map(v=>Math.max(v.actual||0,(v.sales||0)+(v.maintenance||0))))*1.15/1000000)*1000000;
 const left=64,right=24,top=22,bottom=44,width=700,height=440;
 const x=i=>left+i*(width-left-right)/11,y=v=>height-bottom-v/max*(height-top-bottom);
 const segments=[];let current=[];
 for(let i=0;i<data.length;i++){
  if(data[i].actual===null){if(current.length)segments.push(current);current=[];}
  else current.push(`${x(i)},${y(data[i].actual)}`);
 }if(current.length)segments.push(current);
 const axis=[0,monthlyTarget,max].filter((v,i,a)=>a.indexOf(v)===i).map(v=>`<line x1="${left}" y1="${y(v)}" x2="${width-right}" y2="${y(v)}" stroke="#dce7ef"/><text x="${left-7}" y="${y(v)+4}" text-anchor="end" fill="#58758e" font-size="17">${(v/10000).toLocaleString('ja-JP')}万</text>`).join('');
 const bars=data.map((v,i)=>{
  if(v.actual===null)return '';
  const sales=v.sales||0,maintenance=v.maintenance||0,bx=x(i)-14,base=y(0);
  return `${sales?`<rect x="${bx}" y="${y(sales)}" width="28" height="${base-y(sales)}" fill="#2876a7"><title>${v.month}月 営業 ${yen(sales)}</title></rect>`:''}${maintenance?`<rect x="${bx}" y="${y(sales+maintenance)}" width="28" height="${y(sales)-y(sales+maintenance)}" fill="#1e806d"><title>${v.month}月 メンテ ${yen(maintenance)}</title></rect>`:''}`;
 }).join('');
 $('#monthly-progress').innerHTML=`<svg class="line-chart" viewBox="0 0 ${width} ${height}" role="img" aria-label="全体売上の折れ線と、営業・メンテ売上の積み上げ棒グラフ。目標は毎月450万円。">
 ${axis}<line x1="${x(0)}" y1="${y(monthlyTarget)}" x2="${x(11)}" y2="${y(monthlyTarget)}" stroke="#8a9ba8" stroke-width="2" stroke-dasharray="7 5"/>
 ${bars}
 ${segments.map(points=>points.length>1?`<polyline points="${points.join(' ')}" fill="none" stroke="#d64051" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>`:'').join('')}
 ${data.map((v,i)=>v.actual===null?'':`<circle cx="${x(i)}" cy="${y(v.actual)}" r="5" fill="#d64051" stroke="#fff" stroke-width="1.5"><title>${v.month}月 全体売上 ${yen(v.actual)}</title></circle>`).join('')}
 ${data.map((v,i)=>`<text x="${x(i)}" y="${height-12}" text-anchor="middle" fill="#42627d" font-size="17">${v.month}月</text>`).join('')}</svg><div class="chart-legend"><span><i style="background:#d64051"></i>全体売上（折れ線）</span><span><i style="background:#2876a7"></i>営業</span><span><i style="background:#1e806d"></i>メンテ</span><span><i style="background:#8a9ba8"></i>目標 450万円</span></div>`;
 const periods=[['上期','6〜11月',data.slice(0,6)],['下期','12〜5月',data.slice(6)],['年間','6〜5月',data]];
 $('#period-progress').innerHTML=periods.map(([label,period,items])=>{const actual=items.reduce((sum,v)=>sum+(v.actual||0),0),target=items.length*monthlyTarget,count=items.filter(v=>v.actual!==null).length;return `<section class="period-card"><h3>${label}<span>（${period}）</span></h3><dl><div class="target"><dt>目標</dt><dd>${yen(target)}</dd></div><div><dt>実績</dt><dd>${yen(actual)}</dd></div><div><dt>稼働</dt><dd>${count}/${items.length}か月</dd></div><div class="progress"><dt>進捗</dt><dd>${Math.round(actual/target*100)}%</dd></div></dl></section>`;}).join('');
 $('#fresh-chart').innerHTML=barChart(data,[{key:'fresh',name:'戸建真水実績',color:'#2876a7'}],'件');
 $('#pt-chart').innerHTML=barChart(data,[{key:'pt',name:'メンテPT',color:'#1e806d'}],'PT');
 $('#pt-note').textContent=data.some(x=>x.maintenance===null&&x.pt!==null)?'売上が未入力でPTの記載がある月は、年間表のPTを表示します。':'';
}
function updateAnnualRepCounts(book,d,n,linked=false){
 // Keep the personal figures entered in the annual workbook, even when monthly figures differ.
 if((!linked&&annualRepCounts(book,n))||d.repCountsError)return;
 const sales=book.sheets['営業'];if(!sales)throw Error('年間ファイルに「営業」がありません。');
 const sc=monthCol(n,68);
 ['浅野','小林','西沢','遠藤'].forEach((name,i)=>{
  const x=d.repCounts[name];if(!x)throw Error(`確定ファイルに${name}の真水実績がありません。`);
  for(const [start,v] of [[13,x.fresh],[21,x.cancel],[9,x.result]]){
   const r=[0,1,2,3].map(j=>start+j).find(r=>repName(sales.map['C'+r])===name);
   if(!r)throw Error('営業の担当者欄を確認してください。');
   if(!setFormulaCache(sales,sc+r,v))setCell(sales,sc+r,v);
  }
 });
 book.zip.file(sales.path,serialize(sales.doc));
 let calc=book.book.getElementsByTagNameNS(ns,'calcPr')[0];if(!calc){calc=book.book.createElementNS(ns,'calcPr');book.book.documentElement.appendChild(calc);}
 calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');calc.setAttribute('calcMode','auto');
 book.zip.file('xl/workbook.xml',serialize(book.book));
}
// Some second-half 戸建 subtotals reference only シェアド. Expand this exact shared
// formula to independent links before adjusting the imported month's subtotal.
function prepareSubtotal(sheet,c){
 const formulas=[...sheet.doc.getElementsByTagNameNS(ns,'f')];
 // Row 78 already includes all three categories. Do not count that subtotal twice.
 const gain=formulas.find(f=>f.parentElement.getAttribute('r')===c+'76');
 if(gain?.textContent==='SUM('+c+'78:'+c+'81)'&&!gain.hasAttribute('si')&&sheet.map.D76==='獲得'){
  gain.textContent='SUM('+c+'79:'+c+'81)';
 }
 const formula=formulas.find(f=>f.parentElement.getAttribute('r')===c+'31');
 if(!formula||sheet.map.D31!=='戸建'||sheet.map.D41!=='既存')return;
 const shared=formula.getAttribute('si');
 const group=shared===null?[formula]:formulas.filter(f=>f.getAttribute('si')===shared);
 const anchor=group.find(f=>f.textContent);
 if(!anchor||anchor.textContent!==anchor.parentElement.getAttribute('r').replace('31','40')||
    group.some(f=>!/^([E-P])31$/.test(f.parentElement.getAttribute('r'))))return;
 for(const f of group){
  const col=f.parentElement.getAttribute('r')[0];
  for(const attr of ['si','ref','t'])f.removeAttribute(attr);
  f.textContent=col===c?'SUM('+col+'40:'+col+'41)':col+'40';
 }
}
async function updateAnnual(book,d,n,linked=false){
 const annual=book.sheets['部署売上'],sales=book.sheets['営業'];if(!annual||!sales||!book.sheets['メンテ'])throw Error('年間ファイルに「部署売上」「営業」「メンテ」が揃っていません。');
 const c=monthCol(n,69);
 if(String(annual.map[c+'1']??'').normalize('NFKC').trim()!==n+'月')throw Error('部署売上の'+c+'列が'+n+'月ではありません。');
 if(Math.abs(d.sales.total+d.m.total-d.overall)>1)throw Error(n+'月の合計に営業・メンテ以外の売上があります。');
 prepareSubtotal(annual,c);
 const put=(r,v)=>{
  const ref=c+r;
  if(!linked&&r>=75&&annual.map[ref]&&Number(annual.map[ref])!==0)return;
  if(!setFormulaCache(annual,ref,v))setCell(annual,ref,v);
 };
 for(const [r,,v] of departmentAmounts(d))put(r,v);
 const personal=linked?null:annualRepCounts(book,n);
 for(const [r,key,fallback] of [[75,'result',d.counts.result],[76,'fresh',d.counts.gain],[77,'cancel',d.counts.cancel]]){const amount=personal?repTotal(personal,key):fallback;if(amount!==null)put(r,amount);}
 for(const [r,v] of [[78,d.counts.shared+d.counts.existing+d.counts.tenant],[79,d.counts.shared],[80,d.counts.existing],[81,d.counts.tenant],[82,d.counts.op],...[85,86,87,88].map((r,i)=>[r,d.counts.tochigi[i]]),...[90,91,92,93].map((r,i)=>[r,d.counts.koga[i]])])put(r,v);
 const tochigi=d.m.tochigi.reduce((a,b)=>a+b,0),koga=d.m.koga.reduce((a,b)=>a+b,0);
 for(const [r,v] of [[17,tochigi],[18,koga],[48,d.m.total],[49,tochigi],[50,koga],[52,tochigi],[58,koga],
  [14,d.overall],[15,d.sales.total],[16,d.m.total],[20,d.overall],[27,d.sales.total],[28,d.sales.total],
  [30,d.sales.total-d.sales.fixed+d.sales.cancel],[31,d.sales.shared+d.sales.existing],[32,d.sales.tenant],
  [33,d.sales.op],[34,d.sales.fixed],[35,d.sales.cancel],[37,d.sales.total],[39,d.sales.total-d.sales.fixed+d.sales.cancel],
  [47,d.m.total]])setFormulaCache(annual,c+r,v);
 for(let r=97;r<=100;r++){
  const name=repName(annual.map['D'+r]);
  const fresh=(personal?.rows||(!d.repCountsError&&d.repCounts))?.[name]?.fresh;
  if(Number.isFinite(fresh)&&(linked||!String(annual.map[c+r]??'').trim())){
   if(linked)setCell(annual,c+r,fresh);else put(r,fresh);
  }
 }
 if(linked){
  // Corrected ② is authoritative for this month. Keep independent months intact,
  // and write through the November maintenance sheet's reverse links.
  const sc=monthCol(n,68),maintenance=book.sheets['メンテ'];
  const formulas=new Map([...annual.doc.getElementsByTagNameNS(ns,'f')].map(f=>[f.parentElement.getAttribute('r'),f]));
  function formula(r,expr,v){
   const ref=c+r,f=formulas.get(ref);
   if(f?.hasAttribute('si')&&f.getAttribute('ref')!==ref&&f.getAttribute('ref')!==ref+':'+ref)return;
   setCell(annual,ref,v);
   const cell=annual.doc.querySelector('c[r="'+ref+'"]'),node=annual.doc.createElementNS(ns,'f');
   node.textContent=expr.replaceAll('@',c);cell.insertBefore(node,cell.firstChild);
  }
  formula(37,'@39+@44-@45',d.sales.total);
  formula(52,'SUM(@53:@56)',tochigi);
  formula(75,'@76-@77',d.counts.result);
  if(d.counts.gain===d.counts.shared+d.counts.existing+d.counts.tenant){
   formula(76,'SUM(@79:@81)',d.counts.gain);
   formula(78,'SUM(@79:@80)',d.counts.shared+d.counts.existing);
  }else{
   setCell(annual,c+'76',d.counts.gain);setCell(annual,c+'78',d.counts.shared+d.counts.existing);
  }
  for(const [r,v] of [[32,d.sales.tenant],[33,d.sales.op],[34,d.sales.fixed],[35,d.sales.cancel]]){
   if(!formulas.has(c+r))formula(r,'@'+(r+10),v);
  }
  for(const [r,v] of [[66,d.counts.result],[67,d.counts.result],[69,d.counts.gain],[70,d.counts.gain],
    [72,d.counts.cancel],[73,d.counts.cancel]])setFormulaCache(annual,c+r,v);
  if(!d.repCountsError&&!formulas.has(c+'96'))formula(96,'SUM(@97:@100)',d.counts.gain);
  if(!d.repCountsError)setFormulaCache(annual,c+'96',d.counts.gain);
  if(Number.isFinite(d.mobile))put(83,d.mobile);
  for(const [row,start,values] of [[85,15,d.counts.tochigi],[90,24,d.counts.koga]]){
   for(const [i,v] of values.entries()){
    const target=sc+(start+i),f=formulas.get(c+(row+i));
    const code=f?.textContent.replace(/['$]/g,'');
    if(code&&code!=='メンテ!'+target)throw Error('部署売上 '+c+(row+i)+' のメンテ参照先を確認してください。');
    if(code)setCell(maintenance,target,v);
    else setFormulaCache(maintenance,target,v);
   }
  }
  book.zip.file(maintenance.path,serialize(maintenance.doc));
 }
 updateAnnualRepCounts(book,d,n,linked);
 // Formula cells and unrelated months stay intact. Excel refreshes dependent cached values on open.
 let calc=book.book.getElementsByTagNameNS(ns,'calcPr')[0];if(!calc){calc=book.book.createElementNS(ns,'calcPr');book.book.documentElement.appendChild(calc);}calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');calc.setAttribute('calcMode','auto');
 book.zip.file('xl/workbook.xml',serialize(book.book));
 for(const sh of [annual,sales])book.zip.file(sh.path,serialize(sh.doc));

}
async function syncAnnual(){
 const y=Number(year.value);
 if(!files.annual)return 0;
 // Rebuild from the user's input so replacing a monthly file refreshes auto-filled months.
 const base=await readItem(y+':original');
 const original=base||files.annual;
 const book=await loadBook(original),monthly=book.sheets['部署売上'].map;
 let count=0;
 for(const m of fiscalMonths){
  const key=storageKey('confirmed',m,y);
  const cf=await readItem(key);
  if(!cf)continue;
  const c=monthCol(m,69);
  const hash=await readItem(key+':linked');
  const linked=Boolean(hash&&hash===await digest(cf));
  if(!linked&&hasDepartmentData(monthly,c))continue;
  const source=await loadBook(cf,['実績','栃木キャン','栃木PK']);
  if(linked)checkPrices(source);
  await updateAnnual(book,checkedConfirmation(source),m,linked);
  count++;
 }
 if(count){
  const output=await book.zip.generateAsync({type:'blob',compression:'DEFLATE'});
  const updated=new File([output],y+'年度_更新済.xlsx',{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  if(!base)await writeItem(y+':original',original);
  await writeItem(y+':annual',updated);files.annual=updated;fileLabel('annual');
 }
 return count;
}

function render(annual,months,nextJune,sales,d,warnings){
 const n=Number(month.value),y=Number(year.value);
 const personal=annualRepCounts(annual,n);
 const data=chartData(annual,months),current=data.find(item=>item.month===n);
 const annualEntered=hasDepartmentData(annual.sheets['部署売上']?.map,monthCol(n,69));
 warnings.push(...(personal?.warnings||[]));
 if(d){
  if(d.repCountsError)warnings.push(personal?'月次確定ファイルの個人実績と合計に差があります。個人件数は年間ファイルの入力値を表示しています。':d.repCountsError);
  if(annualEntered&&(current.sales!==d.sales.total||current.maintenance!==d.m.total))warnings.push(`年間ファイルを優先しています。確定ファイルの内訳は営業 ${yen(d.sales.total)}・メンテ ${yen(d.m.total)}、年間ファイルは営業 ${yen(current.sales)}・メンテ ${yen(current.maintenance)} です。`);
  const unallocated=d.sales.shared+d.sales.existing+d.sales.tenant+d.sales.op-Object.values(d.repSales).reduce((a,b)=>a+b,0);
  if(unallocated)warnings.push(`担当者別元売上と営業区分売上の差額 ${yen(unallocated)} は担当者に配賦していません。固定費も担当者別には含めません。`);
  if(Math.abs(d.overall-d.sales.total-d.m.total)>1)warnings.push('確定ファイルの合計に営業・メンテ以外の売上が含まれます。');
 }
 if(sales&&sales.sourceMonth!==n)warnings.push('営業実績表の月を確認してください。');
 $('#warning').hidden=!warnings.length;$('#warning').textContent=warnings.join('　');
 renderProgress(data);
 const preview=salesPreview(sales,y,n);
 const kpis=renderSalesView({$,yen,personal,confirmed:d,annual,month:n,normalizeName:repName,
  salesTotal:current.sales,preview});
 renderSelectedMonth({$,yen,current,kpis,preview});
 const period=(n<6?y+1:y)+'年'+n+'月';
 $('#maintenance-month').innerHTML=maintenanceSection('月間メンテ実績',period,[months[n]],true);
 $('#maintenance-periods').innerHTML=maintenancePeriods(y,months,nextJune).map(items=>maintenanceSection(...items)).join('');
 detailAvailable=Boolean(personal||d||sales||current.actual!==null);
 hasMaintenance=Boolean(nextJune||Object.values(months).some(Boolean));
 $('#result').hidden=!files.annual&&!detailAvailable&&!hasMaintenance;
 const kinds=[files.sales&&'① 営業',files.confirmed?'② 確定':currentDraft&&'② 自動計算（確認待ち）'].filter(Boolean);
 const saved=kinds.length?kinds.join('・')+'を保管済み':'① 営業・② 確定は未保管';
 const source=annualEntered?'③年間ファイルの「部署売上」を表示しています。':d?'月次確定ファイルの実績を表示しています。':'';
 message(period+'　'+saved+'。'+source,kinds.length?'ok':'');
 showView();
}

async function validate(kind,picked,n,y,automatic=false){
 const name=picked.name.normalize('NFKC');
 const date=name.match(/(20\d{2}|令和\d{1,2})[年.\-_ ]+\s*(\d{1,2})月/);
 if(kind!=='annual'&&date){
  const calendarYear=date[1].startsWith('令和')?2018+Number(date[1].slice(2)):Number(date[1]);
  if(calendarYear!==(n<6?y+1:y)||Number(date[2])!==n)throw Error('ファイル名と選択した年月が異なります。'+calendarYear+'年'+Number(date[2])+'月の枠を選んでください。');
 }
 if(kind==='sales'){
  const parsed=await parseReport(picked);
  if(parsed.calendarYear!==(n<6?y+1:y))throw Error('営業実績表の契約年が選択年度と異なります。');
  if(parsed.sourceMonth!==n)throw Error('この営業実績表は'+parsed.sourceMonth+'月です。選択月を確認してください。');
 }else if(kind==='confirmed'){
  if(/未確定|転記済み|ひな形|雛形|テンプレート/.test(name))throw Error('下書きです。Excelで確認・再計算して月次確定ファイルとして保存してください。');
  const book=await loadBook(picked,['実績','栃木キャン','栃木PK']);
  checkPrices(book);
  const data=checkedConfirmation(book);
  if(!automatic&&Math.abs(data.sales.total+data.m.total-data.overall)>1)throw Error('合計に営業・メンテ以外の金額が入っています。②の実績を確認してください。');
  const dates=Array.from({length:132},(_,i)=>Number(data.pk['B'+(i+6)])).filter(v=>Number.isFinite(v)&&v>20000);
  if(automatic&&!dates.length&&!data.overall&&!data.m.total&&!data.sales.total)throw Error('空の月次確定ファイルは保留しました。');
  if(dates.length&&!dates.some(v=>{
   const date=new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000);
   return date.getUTCFullYear()===y+(n<6?1:0)&&date.getUTCMonth()+1===n;
  }))throw Error('栃木PKの契約日と対象年月が一致しません。');
  confirmationCache.delete(storageKey(kind,n,y));
 }else{
  const book=await loadBook(picked,['部署売上','営業','メンテ']);
  if(!book.sheets['部署売上']||!book.sheets['営業']||!book.sheets['メンテ'])throw Error('年間ファイルに「部署売上」「営業」「メンテ」がありません。');
  const sourceYear=String(book.sheets['部署売上'].map.B1??'').normalize('NFKC').match(/(20\d{2})年/);
  if(sourceYear&&Number(sourceYear[1])!==y)throw Error('年間ファイルと選択した年度が異なります。');
 }
}
function download(blob,name){
 const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);
}
$('#save').onclick=()=>run(async()=>{
 message('年間ファイルを準備中…');
 await syncAnnual();
 download(files.annual,files.annual.name);
 message('保管済みの年間ファイルをダウンロードしました。','ok');
});
$('#backup').onclick=()=>run(async()=>{
 message('年度のバックアップを準備中…');
 const y=Number(year.value);
 const backup=await backupFiles(y,async key=>key===y+':annual'?(await readItem(y+':original')||await readItem(key)):readItem(key));
 download(backup,'PKONE_'+y+'年度.zip');
 message('年度のバックアップをダウンロードしました。','ok');
});
$('#restore').onchange=e=>{
 const picked=e.target.files[0];e.target.value='';
 if(!picked)return;
 run(async()=>{
  message('バックアップを確認中…');
  const pending=await readBackup(picked,Number(year.value),await allKeys(),validate);
  if(!pending.length){await loadSelection();message("すべて保管済みです。ファイルの変更はありません。","ok");return;}
  await storeMissing(db,pending);
  files.annual=await readItem(year.value+':annual');
  await refreshAfterImport(pending.length+'ファイルを復元しました。保管済みのファイルは維持しました。');
 });
};
window.addEventListener('storage',event=>{
 if(event.key?.startsWith('cable-price-')&&db&&!busy)run(loadSelection);
});
async function refreshAfterImport(note){
 let error;
 try{await syncAnnual();}catch(err){error=err;}
 await loadSelection();
 if(error)message('保管済みです。年間ファイルへの反映に失敗しました。'+error.message,'error');
 else if(note)message(note,'ok');
}
for(const kind of Object.keys(files))$('#'+kind).addEventListener('change',e=>{
 const file=e.target.files[0];e.target.value='';
 if(!file||!db)return;
 run(async()=>{
  const y=Number(year.value),n=Number(month.value);
  message(file.name+'を確認して保管中…');
  const picked=new File([await fileBytes(file)],file.name,{type:file.type,lastModified:file.lastModified});
  await validate(kind,picked,n,y);
  if(kind==='annual'){
   // Replace the base and the downloadable copy atomically.
   const record={kind:'pkone-file-bytes-v1',name:picked.name,type:picked.type,lastModified:picked.lastModified,data:await fileBytes(picked)};
   await new Promise((resolve,reject)=>{
    const tx=db.transaction('items','readwrite'),store=tx.objectStore('items');
    store.put(record,y+':annual');store.delete(y+':original');
    tx.oncomplete=()=>resolve();tx.onabort=()=>reject(tx.error||Error('保管を中断しました。'));
   });
  }else if(kind==='confirmed'){
   // Tie the preference to these exact bytes, even if ③ is registered later.
   const key=storageKey(kind,n,y),hash=await digest(picked),data=await fileBytes(picked);
   await new Promise((resolve,reject)=>{
    const tx=db.transaction('items','readwrite'),store=tx.objectStore('items');
    store.put({kind:'pkone-file-bytes-v1',name:picked.name,type:picked.type,lastModified:picked.lastModified,data},key);
    store.put(hash,key+':linked');
    tx.oncomplete=resolve;tx.onabort=()=>reject(tx.error||Error('②の保存を中断しました。'));
   });
  }else await writeItem(storageKey(kind,n,y),picked);
  files[kind]=picked;
  await refreshAfterImport(kind==='confirmed'?(files.annual?n+'月の②「実績」を年間表「部署売上」に反映しました。更新版は上のボタンで保存できます。':'②を保管しました。③に年間ファイルを登録すると反映されます。'):'');
 });
});
function renderPortable(file){
 const n=Number(month.value),y=file.year,item=file.months[n];
 const data=fiscalMonths.map(m=>file.months[m]?.row??{month:m,actual:null,sales:null,fresh:null,maintenance:null,pt:null});
 const current=data.find(r=>r.month===n);
 const records=Object.fromEntries(fiscalMonths.map(m=>[m,file.months[m]?.record]));
 const period=(n<6?y+1:y)+'年'+n+'月';
 $('#snapshot').hidden=$('#comparison').hidden=true;
 $('#warning').hidden=!item?.view.different;
 $('#warning').textContent=item?.view.different?'年間ファイルの営業売上と月次確定ファイルに差があります。合計は年間ファイル、内訳は月次確定ファイルの金額です。':'';
 renderProgress(data);
 const preview=item?.preview;
 const kpis=renderSalesView({$,yen,view:item?.view,preview,annual:{sheets:{}},month:n,normalizeName:repName});
 renderSelectedMonth({$,yen,current,kpis,preview});
 $('#maintenance-month').innerHTML=maintenanceSection('月間メンテ実績',period,[records[n]],true);
 $('#maintenance-periods').innerHTML=maintenancePeriods(y,records,file.nextJune).map(items=>maintenanceSection(...items)).join('');
 if(!records[n]&&current.maintenance!=null){
  $('#maintenance-kpi').textContent=yen(current.maintenance);
  $('#maintenance-month .coverage').textContent='この月はメンテの合計のみです。';
 }
 detailAvailable=Boolean(item);
 hasMaintenance=Boolean(current.maintenance!=null||file.nextJune||Object.values(records).some(Boolean));
 $('#result').hidden=false;
 const date=new Date(file.created).toLocaleString('ja-JP',{month:'numeric',day:'numeric',hour:'2-digit',minute:'2-digit'});
 const kind=!item?'未入力':kpis[0].preview?'営業速報':item.view.confirmed?'確定表あり':'集計';
 message(period+'　'+kind+'　スマホ用 '+file.present.length+'か月分（'+date+' 作成）',item?'ok':'');
 showView();
}

$('#export-mobile').onclick=()=>run(async()=>{
 if(!exportView)throw Error('この年度の実績を読み込んでください。');
 message('年度内の実績をまとめています…');
 const text=await exportView(),file=readMobile(text);
 const incomplete=file.present.filter(m=>file.months[m].preview&&file.months[m].view.kpis[0].value===null);
 if(incomplete.length&&!confirm(incomplete.map(m=>m+'月').join('・')+'の営業売上が未入力です。単価やキャンセルを確認する前に、件数だけで保存しますか？')){
  message('保存を取り消しました。営業単価とキャンセルをご確認ください。');return;
 }
 download(new Blob([text],{type:'application/json'}),'PKONE_'+file.year+'年度_スマホ用.json');
 message(file.present.map(m=>m+'月').join('・')+'の集計を保存しました。スマホで「スマホ用を開く」から選択してください。','ok');
});
$('#open-mobile').onchange=e=>{
 const picked=e.target.files[0];e.target.value='';
 if(!picked)return;
 run(async()=>{
  if(picked.size>100000)throw Error('スマホ用のJSONファイルを選んでください。');
  const text=await picked.text(),file=readMobile(text),y=file.year;
  if(![...year.options].some(opt=>Number(opt.value)===y))throw Error('選択可能な年度のファイルを使用してください。');
  const old=await readItem(phoneKey(y));
  if(old){
   const prior=readMobile(old.text);
   if(needsConfirmation(prior,file)&&!confirm('前回より古いか、前回の実績が一部ないファイルです。スマホ用の表示を差し替えますか？'))return;
  }
  await writeItem(phoneKey(y),{active:true,text});
  $('#transfer').open=false;
  year.value=String(y);month.value=String(file.present.at(-1));
  await writeItem('selection',{year:y,month:Number(month.value)});
  await loadSelection();
 });
};
$('#toggle-view').onclick=()=>run(async()=>{
 const key=phoneKey(year.value),saved=await readItem(key);
 if(!saved)return;
 await writeItem(key,{...saved,active:!portable});
 await loadSelection();
});
function selectPeriod(){
 if(!db)return;
 run(async()=>{
  await writeItem('selection',{year:Number(year.value),month:Number(month.value)});
  await loadSelection();
 });
}
$('#archive-months').onclick=e=>{
 const button=e.target.closest('button[data-month]');
 if(button&&!button.disabled){month.value=button.dataset.month;selectPeriod();}
};
month.addEventListener('change',selectPeriod);year.addEventListener('change',selectPeriod);
window.addEventListener('resize',sizeViewSummary);
for(const hash of ['#dashboard','#sales','#maintenance']){
 const link=document.querySelector(`.side-menu a[href$="${hash}"]`);
 link?.addEventListener('click',event=>{if(location.hash===hash){event.preventDefault();showView();}});
}
window.addEventListener('hashchange',showView);showView();initialize();
