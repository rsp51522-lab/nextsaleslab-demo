import {localRates} from './sales-calc.js?v=closing1';
// Work only on a private copy of the standard eight-sheet PKONE workbook.
import {buildDraft,validateTemplate} from './draft.js?v=closing1';

import {masterKey,masterName} from './inbox.js?v=closing1';
const type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const serialize=node=>new XMLSerializer().serializeToString(node);
const nodes=(root,name)=>Array.from(root.getElementsByTagNameNS('*',name));
const layouts=['実績','栃木PK','古河 PK','栃木キャン','古河キャン','栃木メンテ','古河サポート (2)','Sheet1'];

// Remove period-specific values, including all contract, support and cancellation
// details. The unit price rows, labels, styles and formula definitions stay local.
export function clearMonthlyValue(name,col,r){
 const between=(start,end)=>r>=start&&r<=end;
 switch(name){
  case '実績':return col==='A'&&[3,4,5].includes(r)||col==='F'&&between(64,68);
  case '栃木PK':return between(6,137)||r===2&&col==='R'||col==='E'&&between(201,215);
  case '古河 PK':return between(6,82)||col==='BS'&&between(98,109)||col==='G'&&between(132,146);
  case '栃木キャン':return between(5,38)||r===2&&col==='P'||between(53,56)&&(col.length>1||col>='I');
  case '古河キャン':return between(6,124)||col==='BQ'&&between(139,150)||col==='E'&&between(170,184);
  case '栃木メンテ':return between(7,37)&&col!=='A'||r===1&&col!=='A';
  case '古河サポート (2)':return between(7,37)&&col!=='C'||col==='D'&&between(47,48);
  case 'Sheet1':return true;
 }
 throw Error('共通書式に未対応のシートがあります。');
}

function clearValue(cell){
 cell.replaceChildren();
 for(const a of ['t','cm','vm','ph'])cell.removeAttribute(a);
}

function resetView(doc){
 for(const view of nodes(doc,'sheetView')){
  view.removeAttribute('topLeftCell');
  const pane=nodes(view,'pane')[0];
  if(!pane)continue;
  const x=Number(pane.getAttribute('xSplit')),y=Number(pane.getAttribute('ySplit'));
  if(pane.getAttribute('state')!=='frozen'||x>25)continue;
  const first=String.fromCharCode(65+x)+(y+1);
  pane.setAttribute('topLeftCell',first);
  for(const s of nodes(view,'selection')){
   if(s.getAttribute('pane')==='bottomRight'){
    s.setAttribute('sqref',first);s.setAttribute('activeCell',first);
   }
  }
 }
}

async function readXml(zip,path){
 const file=zip.file(path);
 if(!file)throw Error('共通書式の構成が異なります。');
 const doc=new DOMParser().parseFromString(await file.async('string'),'application/xml');
 if(nodes(doc,'parsererror').length)throw Error('書式を読み取れません。');
 return doc;
}

async function cleanPackage(zip){
 // Exclude cached calculation order, author metadata and embedded add-ins.
 const removed=/^(?:xl\/(?:webextensions\/|calcChain\.xml)|docProps\/core\.xml)/i;
 for(const path of Object.keys(zip.files)){
  if(removed.test(path)){zip.remove(path);continue;}
  if(zip.files[path].dir)continue;
  if(!/^(?:\[Content_Types\]\.xml|_rels\/\.rels|docProps\/app\.xml|xl\/(?:workbook\.xml|_rels\/workbook\.xml\.rels|theme\/theme\d+\.xml|worksheets\/sheet\d+\.xml|(?:sharedStrings|styles|metadata)\.xml))$/i.test(path)){
   throw Error('画像や外部リンクを含まない標準の確定.xlsxを指定してください。');
  }
 }
 for(const path of ['[Content_Types].xml','_rels/.rels','xl/_rels/workbook.xml.rels']){
  const doc=await readXml(zip,path);
  for(const entry of [...doc.documentElement.children]){
   const target=entry.getAttribute('PartName')||entry.getAttribute('Target')||'';
   if(removed.test(target.replace(/^\//,''))||target==='calcChain.xml')entry.remove();
   else if(entry.getAttribute('TargetMode')==='External')throw Error('外部リンクのある書式は使えません。');
  }
  zip.file(path,serialize(doc));
 }
}

export async function createMaster(source,loadBook){
 const {book,sheets,zip}=await loadBook(source);
 if(Object.keys(sheets).length!==layouts.length||layouts.some(name=>!sheets[name])){
  throw Error('「実績」「栃木PK」など8シートの確定.xlsxを指定してください。');
 }
 if(book.getElementsByTagNameNS(ns,'workbookPr')[0]?.getAttribute('date1904')==='1')throw Error('1904年のシリアル値には対応していません。');
 await cleanPackage(zip);
 stampPeriod({sheets,zip});
 const strings=zip.file('xl/sharedStrings.xml')?await readXml(zip,'xl/sharedStrings.xml'):null;
 const entries=strings?nodes(strings,'si'):[];
 const used=new Map();
 let references=0;
 for(const name of layouts){
  const sheet=sheets[name];
  for(const cell of nodes(sheet.doc,'c')){
   const ref=cell.getAttribute('r');
   const [,col,row]=ref.match(/^([A-Z]+)(\d+)$/);
   const f=cell.getElementsByTagNameNS(ns,'f')[0];
   if(name==='実績'&&['A3','A4','A5'].includes(ref)){clearValue(cell);sheet.map[ref]='';continue;}
   if(f){
    // A shared formula must never lose its definition or keep the old result.
    cell.getElementsByTagNameNS(ns,'v')[0]?.remove();
    cell.removeAttribute('t');
    sheet.map[ref]='';
    continue;
   }
   if(clearMonthlyValue(name,col,Number(row))){
    clearValue(cell);sheet.map[ref]='';continue;
   }
   if(cell.getAttribute('t')==='s'){
    const value=cell.getElementsByTagNameNS(ns,'v')[0];
    if(!value){clearValue(cell);continue;}
    const old=Number(value.textContent);
    if(!entries[old])throw Error('共通書式の文字データが壊れています。');
    if(!used.has(old))used.set(old,used.size);
    value.textContent=String(used.get(old));references++;
   }
  }
  for(const filter of nodes(sheet.doc,'autoFilter'))filter.replaceChildren();
  for(const row of nodes(sheet.doc,'row')){
   if(clearMonthlyValue(name,'F',Number(row.getAttribute('r'))))row.removeAttribute('hidden');
  }
  resetView(sheet.doc);
  zip.file(sheet.path,serialize(sheet.doc));
 }
 validateTemplate({sheets});
 if(strings){
  // The original shared string table also contains names and phone numbers
  // of deleted records, even if Excel no longer shows the cells.
  strings.documentElement.replaceChildren(...Array.from(used.keys(),i=>entries[i]));
  strings.documentElement.setAttribute('uniqueCount',String(used.size));
  strings.documentElement.setAttribute('count',String(references));
  zip.file('xl/sharedStrings.xml',serialize(strings));
 }
 for(const path of nodes(book,'absPath')){
  const parent=path.parentNode.parentNode;
  if(parent.localName==='AlternateContent')parent.remove();else path.remove();
 }
 const calc=nodes(book,'calcPr')[0];
 if(!calc)throw Error('Excelの計算設定がない書式です。');
 calc.setAttribute('calcMode','auto');calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');
 zip.file('xl/workbook.xml',serialize(book));
 const data=await zip.generateAsync({type:'arraybuffer',compression:'DEFLATE'});
 return new File([data],masterName,{type});
}

export function stampPeriod(book,year,month){
 const period=year?year+'年'+month+'月':'月次';
 const monthName=month?month+'月':'';
 const titles={
  '実績':{A1:period+'　部署実績'},
  '栃木PK':{B1:period+'　実績管理表'},
  '古河 PK':{B1:period+'　実績管理表',M2:monthName},
  '栃木キャン':{B1:period+'　実績管理表'},
  '古河キャン':{B1:period+'　実績管理表',L2:monthName},
  '栃木メンテ':{A1:period+'　メンテナンス日報'},
  '古河サポート (2)':{C2:period+'　メンテ実績表'}
 };
 for(const [name,changes] of Object.entries(titles)){
  const sheet=book.sheets[name];if(!sheet)continue;
  const {doc}=sheet;
  for(const [ref,label] of Object.entries(changes)){
   const cell=doc.querySelector('c[r="'+ref+'"]');
   if(!cell||cell.querySelector('f'))continue;
   const inline=doc.createElementNS(ns,'is'),t=doc.createElementNS(ns,'t');
   t.textContent=label;inline.append(t);
   clearValue(cell);cell.setAttribute('t','inlineStr');cell.append(inline);
  }
  if(year)book.zip.file(sheet.path,serialize(doc));
 }
}

function formulaNotes({sheets},rows){
 const notes=[],broken=[];
 for(const [name,sheet] of Object.entries(sheets)){
  const refs=[];
  for(const formula of nodes(sheet.doc,'f')){
   const ref=formula.parentElement.getAttribute('r');
   const code=formula.textContent.replace(/[\s$]/g,'').toUpperCase();
   if(code.includes('#REF!'))refs.push(ref);
   if(name!=='栃木PK')continue;
   if(ref==='G184'&&code==='SUM(AD147:AG148)')notes.push('栃木PKのG184は単価行も合算します。');
   if(ref==='K146'&&code==='SUM(K6:K95)'&&rows>90)notes.push('栃木PKのK146の集計は95行目までです。');
  }
  if(refs.length)broken.push(name+' '+refs.slice(0,5).join('・')+(refs.length>5?' ほか':''));
 }
 if(broken.length)notes.push('元の書式に参照エラーがあります（'+broken.join('、')+'）。');
 return notes;
}

export async function digest(file){
 const bytes=await crypto.subtle.digest('SHA-256',await file.arrayBuffer());
 return Array.from(new Uint8Array(bytes),v=>v.toString(16).padStart(2,'0')).join('');
}

// A generated report is always separate from approved ② files. Never send an
// unreviewed calculation to the annual workbook or overwrite a signed-off month.
export async function generateMonths({fy,months,keys,readItem,writeItem,loadBook,parseReport,prices=localRates()}){
 const rateKey=await digest(new Blob([JSON.stringify(prices)]));
 const common=keys.has(masterKey)?await readItem(masterKey):null;
 const commonHash=common?await digest(common):'';
 const generated=new Map(),errors=new Map();
 for(const m of months){
  const prefix=fy+':'+m+':';
  if(!keys.has(prefix+'sales'))continue;
  try{
   const local=keys.has(prefix+'template')?await readItem(prefix+'template'):null;
   const template=local||common;
   if(!template)continue;
   const file=await readItem(prefix+'sales');
   const version=['sales1',rateKey,local?await digest(local):commonHash,await digest(file)].join('/');
   const key=prefix+'generated';
   const old=await readItem(key);
   if(old?.version===version&&old.data instanceof ArrayBuffer){generated.set(m,old);continue;}
   const sales=await parseReport(file);
   if(sales.calendarYear!==fy+(m<6?1:0)||sales.sourceMonth!==m)throw Error('①と対象年月が一致しません。');
   const book=await loadBook(template);
   stampPeriod(book,sales.calendarYear,m);
   // Repair only the known broken references on this private copy.
   for(const [name,refs] of [['古河 PK',['BI93','BI94']],['古河サポート (2)',['BT38','BT39']]]){
    const sheet=book.sheets[name];if(!sheet)continue;
    for(const ref of refs){
     const f=sheet.doc.querySelector('c[r="'+ref+'"] f');if(!f)continue;
     if(ref.startsWith('BT')&&/^#REF!\+B[PQ]38\+B[LM]38$/.test(f.textContent))f.textContent=f.textContent.slice(6);
     if(ref.startsWith('BI')&&/SUMIF\(.+,[^",$]+,\$BI/.test(f.textContent)){
      const peer=sheet.doc.querySelector('c[r="BJ'+ref.slice(2)+'"] f')?.textContent;
      if(peer?.startsWith('SUMIF('))f.textContent=peer.replaceAll('BJ','BI');
     }
    }
    book.zip.file(sheet.path,serialize(sheet.doc));
   }
   const output=await buildDraft(book,sales,prices);
   const record={version,name:sales.calendarYear+'.'+m+'月確定_確認用.xlsx',summary:book.summary,data:await output.arrayBuffer(),type,rows:sales.rows,updated:Date.now(),
    notes:formulaNotes(book,sales.rows)};
   await writeItem(key,record);
   generated.set(m,record);
  }catch(error){errors.set(m,error.message);}
 }
 return {generated,errors,common};
}
