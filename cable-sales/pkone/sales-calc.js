import {column} from './inbox.js?v=closing2';

// Master keys refer to the AR layout. Work in the compact 栃木PK layout.
const label=x=>String(x??'').normalize('NFKC').replace(/\s/g,'');
const span=(a,b)=>Array.from({length:b-a+1},(_,i)=>column(a+i));
const productCols=span(10,61);
const groups={
 shared:[...span(13,15),...span(29,32)],
 existing:[...span(10,12),...span(19,21),...span(25,28),'AH',...span(35,39)],
 tenant:[...span(16,18),...span(22,24),'AI','AO'],op:span(41,61)
};
const sum=(items,get)=>items.reduce((n,item)=>n+get(item),0);
const quantity=(rows,c)=>sum(rows,r=>Number(r[c])||0);

export function localRates(store){
 try{
  const storage=store??globalThis.localStorage;
  const rows=JSON.parse(storage?.getItem('cable-price-source')||'[]');
  return rows.flatMap(p=>{
   if(!/^[A-Z]{1,2}$/.test(p.col)||!Number.isInteger(p.index)||column(p.index)!==p.col)return [];
   const raw=storage.getItem('cable-price-'+p.col)??p.price;
   const price=Number(raw);
   return label(raw)&&Number.isSafeInteger(price)&&price>=0?[{col:p.col,price,name:label(p.name)}]:[];
  }).sort((a,b)=>a.col.localeCompare(b.col));
 }catch{return [];}
}

function tariff(prices,index,title){
 const get=i=>prices.find(p=>p.col===column(i));
 const p=get(index>=41?index+2:index);
 if(!title||index<25||index>32)return p?.price;
 const start=index<29?25:29;
 if(['10/1ギガ','10ギガ3ギガ'].includes(title)){
  const keys=title==='10/1ギガ'?[start,start+2]:[start,start+1];
  const rates=keys.map(i=>get(i)?.price);
  return rates[0]===rates[1]?rates[0]:undefined;
 }
 return prices.find(x=>span(start,start+3).includes(x.col)&&x.name===title)?.price;
}

export function calculation(sales,prices){
 const notes=[...(sales.notes||[])],missing=[];
 if(!prices.length)notes.push('単価マスターで営業単価を登録してください。');
 if(sales.cancel===null)notes.push('キャンセルシートがありません。控除額を確認してください。');
 function block(cancel){
  const list=cancel?sales.cancelRecords:sales.records;
  const rates={},qty={},amount={},titles=cancel?sales.cancelNetwork:sales.network;
  for(const [offset,pk] of productCols.entries()){
   const i=offset+10,col=cancel&&i<38?column(i-2):pk,title=titles?.[col];
   const price=tariff(prices,i,title);
   if(list.some(row=>row[col]!=null&&(!Number.isFinite(row[col])||row[col]<0)))throw Error((cancel?'キャンセル':'営業')+'の'+col+'列に数値以外または負の件数があります。');
   qty[col]=quantity(list,col);
   if(price==null&&qty[col]){
    const ref=(cancel?'栃木キャン!':'栃木PK!')+col+(cancel?40:147);
    missing.push({ref,count:qty[col],name:(i>=35&&i<=40?'他力 ':'')+(title||({AY:'IPスティック',BF:'BS再送信',AH:'おくだけNET',AF:'おくだけNET'}[col]||'単価未設定'))});
   }
   rates[col]=price;
   amount[col]=qty[col]*(price??0);
  }
  // AK:AL are unused spacers between the assisted NET services in cancellations.
  if(cancel)for(const c of ['AK','AL']){
   if(list.some(row=>row[c]))throw Error('栃木キャン '+c+'列のサービスを確認してください。');
   qty[c]=0;rates[c]=undefined;amount[c]=0;
  }
  return {qty,rates,amount,total:sum(Object.keys(amount),c=>amount[c])};
 }
 const pk=block(false),cancel=block(true);
 const byGroup=Object.fromEntries(Object.entries(groups).map(([k,cols])=>[k,{count:sum(cols,c=>pk.qty[c]),yen:sum(cols,c=>pk.amount[c])}]));
 return {pk,cancel,summary:{byGroup,gross:pk.total,cancel:cancel.total,net:pk.total-cancel.total,missing,notes}};
}

// Write literal inputs, and cache the same calculated values that Excel will
// recompute from the editable detail/rate rows. Never evaluate spreadsheet text.
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
function writer({doc,map}){
 const rows=new Map(Array.from(doc.getElementsByTagNameNS(ns,'row'),r=>[Number(r.getAttribute('r')),r]));
 const cells=new Map(Array.from(doc.getElementsByTagNameNS(ns,'c'),c=>[c.getAttribute('r'),c]));
 const order=ref=>ref.match(/[A-Z]+/)[0].split('').reduce((x,ch)=>26*x+ch.charCodeAt(0)-64,0);
 function element(tag,value){
  const n=doc.createElementNS(ns,tag);if(value!=null)n.textContent=String(value);return n;
 }
 function at(ref){
  if(cells.has(ref))return cells.get(ref);
  const r=Number(ref.match(/\d+/)[0]);
  let row=rows.get(r);
  if(!row){
   row=element('row');row.setAttribute('r',r);
   const parent=doc.getElementsByTagNameNS(ns,'sheetData')[0];
   parent.insertBefore(row,[...rows].find(([i])=>i>r)?.[1]||null);rows.set(r,row);
  }
  const c=element('c');c.setAttribute('r',ref);
  row.insertBefore(c,[...row.children].find(n=>n.localName==='c'&&order(n.getAttribute('r'))>order(ref))||null);
  cells.set(ref,c);return c;
 }
 function put(ref,value,formula){
  const c=at(ref);
  c.replaceChildren();c.removeAttribute('t');
  if(formula)c.append(element('f',formula));
  if(typeof value==='string'){
   c.setAttribute('t','inlineStr');
   const is=element('is');is.append(element('t',value));c.append(is);
  }else if(value!=null){
   if(!Number.isFinite(value))throw Error(ref+' の計算結果が不正です。');
   c.append(element('v',value));
  }
  map[ref]=String(value??'');
 }
 function cache(ref,value){
  const cell=cells.get(ref);
  if(!cell?.getElementsByTagNameNS(ns,'f').length)return;
  cell.getElementsByTagNameNS(ns,'v')[0]?.remove();
  cell.removeAttribute('t');cell.append(element('v',value));map[ref]=String(value);
 }
 return {put,cache,map,at};
}

function detail(w,records,part,negative,labels){
 const {put,map,cache}=w,start=negative?5:6,end=negative?38:137;
 const count=negative?39:146,rate=count+1,amount=count+2;
 const first=negative?'I':'K',last=negative?'N':'P',net=negative?'X':'Z',endNet=negative?'AF':'AH';
 const tvTenant=negative?'O':'Q',tvEnd=negative?'Q':'S',netTenant=negative?'AG':'AI';
 if(records.length>end-start+1)throw Error('明細行数が書式の上限を超えています。');
 const cols=Object.keys(part.rates);
 const person=negative?'D':'E',nameCol=negative?'G':'H',firstRep=negative?46:153;
 const repRows=Array.from({length:4},(_,i)=>i+firstRep);
 const names=repRows.map(i=>label(map[nameCol+i]));
 if(records.some(r=>!names.includes(label(r[person]))))throw Error('書式の担当者欄にない担当があります。');
 const freshCols=negative?[...span(8,13),...span(23,31),...span(17,19),...span(33,39)]:[...groups.existing,...groups.shared];
 const tenantCols=negative?[...span(14,16),'AG',...span(20,22),'AO']:groups.tenant;
 const data=records.map(r=>({...r,BK:sum(freshCols,c=>Number(r[c])||0),BL:sum(tenantCols,c=>Number(r[c])||0)}));
 for(let r=start;r<=end;r++){
  const rec=data[r-start]||{};
  if(negative&&r-start<records.length){
   for(const [c,v] of Object.entries(records[r-start])){
    const ref=c+r;
    if(map[ref]||w.at(ref).getElementsByTagNameNS(ns,'f').length)throw Error('栃木キャン '+ref+' に入力があります。空の書式を指定してください。');
    put(ref,v);
   }
  }
  const household=negative?'R@:T@,AH@:AN@':'T@:V@,AJ@:AN@';
  const other=negative?'U@:W@,AO@':'W@:Y@,AO@';
  put('BK'+r,rec.BK||0,('SUM('+first+'@:'+last+'@,'+net+'@:'+endNet+'@,'+household+')').replaceAll('@',r));
  put('BL'+r,rec.BL||0,('SUM('+tvTenant+'@:'+tvEnd+'@,'+netTenant+'@,'+other+')').replaceAll('@',r));
  if(!negative)put('BO'+r,(rec.BK||0)+sum(span(16,18),c=>rec[c]||0)*0.8+(rec.AI||0)*0.75,
   ('BK@+SUM(Q@:S@)*0.8+AI@*0.75').replaceAll('@',r));
 }
 for(const [c,title] of Object.entries(labels||{}))put(c+(negative?4:5),title);
 for(const c of cols){
  put(c+rate,part.rates[c]);
  put(c+amount,part.amount[c],c+count+'*'+c+rate);
 }
 for(const c of [...cols,'BK','BL']){
  const n=quantity(data,c);
  put(c+count,n,'SUM('+c+start+':'+c+end+')');
  if(!negative)cache(c+'138',n);
 }
 if(negative){
  for(const c of ['BM','BN','BO'])put(c+count,quantity(data,c),'SUM('+c+'5:'+c+'38)');
  put('BK41',0,'BK39*BK40');
 }
 const persons=new Map();
 for(const i of repRows){
  const name=label(map[nameCol+i]),rows=data.filter(r=>label(r[person])===name);
  const j=(negative?[61,62,63,64]:[176,177,178,179]).find(r=>label(map[(negative?'B':'C')+r])===name);
  if(!j||!name)throw Error('担当別集計の書式が異なります。');
  const qty=Object.fromEntries([...cols,'BK','BL'].map(c=>[c,quantity(rows,c)]));
  for(const [c,v] of Object.entries(qty))put(c+i,v,'SUMIF($'+person+'$'+start+':$'+person+'$'+end+',$'+nameCol+i+','+c+start+':'+c+end+')');
  let total=0;
  for(const c of cols){
   const yen=qty[c]*(part.rates[c]||0);total+=yen;put(c+j,yen,c+'$'+rate+'*'+c+i);
  }
  if(!negative){
   for(const c of span(62,67))put(c+j,0,c+'$147*'+c+i);
   put('G'+i,rows.length,'COUNTIF($E$6:$E$137,H'+i+')');
   put('BO'+i,undefined,'SUMIF($E$6:$E$137,H'+i+',BO6:BO137)');
   for(const [c,formula] of Object.entries({BQ:'SUM(K@:M@,T@:V@,Z@:AC@,AH@,AJ@:AN@)',BR:'SUM(N@:P@,AD@:AG@)',BS:'SUM(AP@:AR@)',BT:'BD@',BU:'AS@',BV:'BE@',BW:'AX@',BX:'AT@'}))
    put(c+i,undefined,formula.replaceAll('@',i));
  }
  const sums=negative?{C:'SUM(I@:Q@,R@:W@)',D:'SUM(X@:AO@)',E:'SUM(AP@:AR@)',F:'SUM(AS@:BJ@)',G:'SUM(BK@:BL@)'}:
   {D:'SUM(K@:Y@)',E:'SUM(Z@:AO@)',F:'SUM(AP@:AR@)',G:'SUM(AS@:BJ@)',H:'SUM(BK@:BL@)'};
  for(const [c,formula] of Object.entries(sums))put(c+j,undefined,formula.replaceAll('@',i));
  put((negative?'H':'J')+j,total,'SUM('+first+j+':BJ'+j+')');
  const fresh=qty.BK+qty.BL;
  cache((negative?'G':'H')+j,fresh);
  persons.set(name,{i,j,total,fresh,qty});
 }
 return persons;
}

export function writeSales(book,sales,prices){
 const pk=writer(book.sheets['栃木PK']),cn=writer(book.sheets['栃木キャン']),s=writer(book.sheets['実績']);
 const {pk:positive,cancel:negative,summary}=calculation(sales,prices);
 const people=detail(pk,sales.records,positive,false,sales.network);
 const lost=detail(cn,sales.cancelRecords,negative,true,sales.cancelNetwork);
 const {gross,cancel,net,byGroup:g,missing}=summary;
 const gain=g.shared.count+g.existing.count+g.tenant.count;
 const loss=sum([...lost.values()],r=>r.fresh);
 cn.put('G66',loss,'SUM(G61:G64)');cn.put('H66',cancel,'SUM(H61:H64)');
 if(sales.cancel!=null&&sales.cancel!==loss)summary.notes.push('キャンセル真水は元表戸建 '+sales.cancel+'件、月次集計は店子込み '+loss+'件です。');
 if(sales.fresh!==gain)summary.notes.push('元表の戸建真水 '+sales.fresh+'件、月次獲得は店子込み '+gain+'件です。');
 for(const [ref,formula] of Object.entries({
  H168:'SUM(K146:P146,T146:V146)',J168:'SUM(K148:P148,T148:V148)',
  H169:'SUM(Z146:AH146,AJ146:AN146)',J169:'SUM(Z148:AH148,AJ148:AN148)',
  H170:'SUM(AP146:AR146)',J170:'SUM(AP148:AR148)',H171:'SUM(AS146:BJ146)',J171:'SUM(AS148:BJ148)',
  H173:'SUM(Q146:S146,W146:Y146)',J173:'SUM(Q148:S148,W148:Y148)',
  H174:'SUM(AI146,AO146)',J174:'SUM(AI148,AO148)',H183:'0',J183:'SUM(E183,G183)',
  D184:'SUM(N146:P146,AD146:AG146)',E184:'SUM(N148:P148)',G184:'SUM(AD148:AG148)',
  D185:'SUM(K146:M146,T146:V146,Z146:AC146,AH146,AJ146:AN146)',
  E185:'SUM(K148:M148,T148:V148)',G185:'SUM(Z148:AC148,AH148,AJ148:AN148)',
  D186:'SUM(Q146:S146,W146:Y146,AI146,AO146)',J186:'SUM(E186,G186)',
  D187:'SUM(AP146:BJ146)',J187:'SUM(AP148:BJ148)',J191:'SUM(J183,J186:J187)',
  BO146:'SUM(BO6:BO137)',J216:'SUM(J206,J210,J214:J215)'
 }))pk.put(ref,undefined,formula);
 const amount=cols=>sum(cols,c=>positive.amount[c]);
 const tvShared=amount(span(13,15)),tvExisting=amount([...span(10,12),...span(19,21)]);
 for(const [ref,v] of Object.entries({D184:g.shared.count,E184:tvShared,G184:g.shared.yen-tvShared,
  D185:g.existing.count,E185:tvExisting,G185:g.existing.yen-tvExisting,D186:g.tenant.count,J186:g.tenant.yen,
  D187:g.op.count,J187:g.op.yen,H167:gain,J167:gross,J181:gross,J191:gross,J197:0,J199:gross,J216:0}))pk.cache(ref,v);

 for(const [r,amount,count] of [[30,g.shared.yen,g.shared.count],[31,g.existing.yen,g.existing.count],
  [32,g.tenant.yen,g.tenant.count],[33,g.op.yen,g.op.count],[34,0,0],[35,cancel,loss],
  [28,gross,gain],[27,net,gain-loss],[26,null,gain-loss]]){
  if(amount!=null)for(const c of ['D','E','F'])s.cache(c+r,c==='F'?0:amount);
  for(const c of ['G','H','I'])s.cache(c+r,c==='I'?0:count);
 }
 for(const r of [9,10,11,13,14,15,20,22,23,48,49,50,51,52]){
  const amount=r<=13?net:r===23?cancel:0;
  for(const c of ['D','E','F'])s.cache(c+r,c==='F'?0:amount);
  if(r>=48)for(const c of ['G','H','I'])s.cache(c+r,0);
 }
 for(let r=59;r<=62;r++){
  const name=label(s.map['B'+r]),person=people.get(name),deduct=lost.get(name);
  if(!person||!deduct)throw Error('実績シートの担当を確認してください。');
  const {i,j,total,qty,fresh}=person;
  const count=cols=>sum(cols,c=>qty[c]);
  const fields={
   C:['SUM(D@:E@)-F@',total-deduct.total],D:['栃木PK!J'+j,total],F:['栃木キャン!H'+deduct.j,deduct.total],
   G:['H@-K@',fresh-deduct.fresh],H:['栃木PK!H'+j,fresh],
   I:['栃木PK!D'+j,count(span(10,24))],J:['栃木PK!E'+j,count(span(25,40))],
   K:['栃木キャン!G'+deduct.j,deduct.fresh],
   L:['栃木PK!BQ'+i,count(groups.existing)],M:['栃木PK!BR'+i,count(groups.shared)],
   N:['栃木PK!BS'+i,count(span(41,43))],O:['栃木PK!BT'+i,qty.BD],P:['栃木PK!BU'+i,qty.AS],
   Q:['栃木PK!BV'+i,qty.BE],R:['栃木PK!BW'+i,qty.AX],S:['栃木PK!BX'+i,qty.AT]
  };
  for(const [c,[formula,value]] of Object.entries(fields))s.put(c+r,value,formula.replaceAll('@',r));
 }
 for(const c of span(6,18))s.cache(c+58,sum([59,60,61,62],r=>Number(s.map[c+r])));
 for(const ref of ['V62','W62'])if(s.at(ref).textContent.includes('#REF!'))s.put(ref);
 if(sales.notes?.length)s.put('A4',sales.notes.join('　'));
 s.put('A3','営業自動計算　固定費とメンテを入力し、Excelで保存して②に登録してください。');
 if(missing.length){
  const refs=missing.map(x=>x.ref).join('、');
  const condition=missing.map(x=>'ISBLANK('+x.ref+')').join(',');
  const msg='要確認　単価未入力分を除く　'+refs;
  const cell=s.at('A5');
  s.put('A5',undefined,'IF(OR('+condition+'),"'+msg+'","単価入力済み")');
  cell.setAttribute('t','str');const v=cell.ownerDocument.createElementNS(ns,'v');v.textContent=msg;cell.append(v);
 }
 return summary;
}

export function checkPrices(book){
 const s=book.sheets['実績'].map;
 if(!String(s.A3||'').startsWith('営業自動計算'))return;
 const refs=[];
 for(const [sheet,first,count] of [['栃木PK',10,146],['栃木キャン',8,39]]){
  const map=book.sheets[sheet].map;
  for(const c of span(first,61)){
   const rate=map[c+(count+1)];
   if(Number(map[c+count])>0&&(!label(rate)||!Number.isSafeInteger(Number(rate))||Number(rate)<0))refs.push(sheet+'!'+c+(count+1));
  }
 }
 if(refs.length)throw Error('要確認　'+refs.join('、')+' の単価をExcelに入力して保存してください。無償の場合は0を入力できます。');
}
