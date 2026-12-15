// Files stay on this device. The year in the filename is a calendar year.
export const masterKey='pkone:monthly-format-v1';
export const masterName='PKONE月次書式.xlsx';
const norm=s=>String(s??'').normalize('NFKC').replace(/\s+/g,'');
const datePattern=/^(令和(?:元|\d{1,2})|20\d{2})[年._-](\d{1,2})月/;
export function identify(name){
 const base=norm(name);
 if(/^(?:確定|PKONE月次書式)\.xlsx$/i.test(base))return {kind:'master'};
 if(/^20\d{2}年(?:度)?\.xlsx$/i.test(base))return {kind:'annual',year:Number(base.slice(0,4))};
 const match=base.match(datePattern);
 if(!match)return null;
 const calendar=match[1].startsWith('令和')?2018+Number(match[1].slice(2).replace('元','1')):Number(match[1]);
 const month=Number(match[2]),tail=base.slice(match[0].length);
 if(month<1||month>12)return null;
 const stamp=tail.match(/(?:_|-)(\d{14})(?:-\d+)?\.xls$/i)?.[1];
 const kind=/^ケーブル(?:テレビ)?実績管理表(?:(?:_|-)\d{14}(?:-\d+)?|\(\d+\))?\.xls$/i.test(tail)?'sales':
  /^確定\.xlsx$/i.test(tail)?'confirmed':/^(ひな形|雛形|テンプレート)\.xlsx$/i.test(tail)?'template':null;
 if(!kind)return null;
 const received=stamp?Date.parse(stamp.replace(/(....)(..)(..)(..)(..)(..)/,'$1-$2-$3T$4:$5:$6+09:00')):null;
 return {kind,year:calendar-(month<6?1:0),month,received};
}

export function candidates(files,year){
 const newest=new Map();
 for(const file of files){
  const slot=identify(file.name);
  if(!slot||slot.kind!=='master'&&slot.year!==year)continue;
  if(slot.kind==='master'&&file.webkitRelativePath&&norm(file.name)==='確定.xlsx')continue;
  const key=slot.kind==='master'?masterKey:slot.kind==='annual'?year+':annual':[year,slot.month,slot.kind].join(':');
  const time=slot.received||file.lastModified;
  if(!newest.has(key)||time>newest.get(key).time)newest.set(key,{...slot,file,key,time});
 }
 return [...newest.values()];
}

// Visit only the selected fiscal year's direct monthly subfolders.
export async function folderFiles(root,year){
 const files=[];
 async function walk(folder,level){
  for await(const entry of folder.values()){
   if(entry.kind==='file'){
    if(identify(entry.name)?.year===year||level===0&&norm(entry.name)===masterName)files.push(await entry.getFile());
   }else if((level===0&&[String(year),String(year+1)].includes(norm(entry.name)))||
     (level<2&&/^(0?[1-9]|1[012])月$/.test(norm(entry.name)))){
    await walk(entry,/月$/.test(norm(entry.name))?2:1);
   }
  }
 }
 await walk(root,0);
 return files;
}

export function column(i){
 let label='';
 for(let n=i+1;n>0;n=Math.floor((n-1)/26))label=String.fromCharCode(65+(n-1)%26)+label;
 return label;
}

// The AP report matches 栃木PK. The AR report has two spare NET columns at AM:AN.
// Check every anchor before reading rows, even if all of the NET counts are zero.
function networkPadding(head){
 const ap=norm(head[41])==='電話',ar=norm(head[43])==='電話';
 if(ap&&ar)throw Error('営業実績表のAP列とAR列の両方に電話の見出しがあります。');
 const gap=ap?0:norm(head[42])==='電話'&&!ar?1:2;
 for(const [i,label] of [[1,'契約日'],[4,'担当'],[5,'名前'],[10,'TV'],[25,'NET'],
  [41+gap,'電話'],[45+gap,'NHK'],[62+gap,'戸建真水合計'],[63+gap,'マンション真水合計']]){
  if(norm(head[i])!==label)throw Error('営業実績表の列配置が異なります。'+column(i)+'列を確認してください。');
 }
 return gap;
}

// Traverse destination columns. BK, BL and BO belong to the workbook's formulas.
export function toTochigi(row,gap=2){
 if(gap&&[38,39].some(i=>row[i]!=null&&row[i]!==''&&row[i]!==0))throw Error('AM・AN列に未対応の値があります。転記を中止しました。');
 const item={};
 for(let i=1;i<=65;i++){
  if(i===62||i===63)continue;
  const value=row[i<38?i:i+gap];
  if(value!=null&&value!=='')item[column(i)]=value;
 }
 return item;
}

// June/July have a single NET block and an earlier cancellation layout.
// Describe the original source columns for each target, never shift an unknown service.
function project(row,keys,start){
 const result={};
 for(let i=start;i<keys.length;i++){
  const key=keys[i],v=row[i];
  if(v==null||v===''||v===0&&!key)continue;
  if(!key)throw Error(column(i)+'列のサービスは転記先が未設定です。');
  if(key!=='-')result[key]=v;
 }
 return result;
}
const seq=(start,end)=>Array.from({length:end-start+1},(_,i)=>column(start+i));
const legacySale=[...seq(0,27),'', '', '', 'AC','AH','AI','AJ','AK','AL','','','AM','AN','AO',...seq(41,61),'-','-','BM','BN'];
const standardCancel=['','C',...seq(3,61),'-','-','BM','BN'];
const legacyCancel=['','C',...seq(3,22),'X','Z','Y','','','AA','AF','AG',...seq(33,40),
 ...seq(41,49),...seq(51,55),...seq(57,61),'-','-','BM','BN'];
export function snapshot(parsed,normalizeName,filename=''){
 const gap=networkPadding(parsed.cells.get(2)||[]);
 const freshCol=62+gap,notes=[],cancelRecords=[];
 const network={},labels=parsed.cells.get(4)||[],cancelLabels=parsed.cancellations.get(4)||[];
 for(let i=25;i<=37;i++){
  const j=gap===1?legacySale.indexOf(column(i)):i;
  if(j>=0&&norm(labels[j]))network[column(i)]=norm(labels[j]);
 }
 const ch=parsed.cancellations.get(2),legacy=norm(ch?.[57])==='戸建真水合計';
 if(ch&&[ [2,'担当'],[3,'名前'],[7,'TV'],[22,'NET'],[legacy?38:40,'電話'],[legacy?42:44,'NHK'],[legacy?57:61,'戸建真水合計'] ].some(([i,s])=>norm(ch[i])!==s))throw Error('キャンセルの列配置を確認してください。');
 const cancelNetwork={};
 for(let i=22;i<(legacy?30:32);i++){
  const dest=(legacy?legacyCancel:standardCancel)[i];
  if(dest&&norm(cancelLabels[i]))cancelNetwork[dest]=norm(cancelLabels[i]);
 }
 if(gap===1)notes.push('旧書式です。既存・シェアドの区分と他力の扱いを確認してください。');
 const reps=Object.create(null),records=[],dates=[];
 const rep=name=>reps[normalizeName(name)]??={rows:0,fresh:0,cancel:0,op:0};
 for(const [i,row] of parsed.cells){
  if(i<5||!Number.isFinite(row[1]))continue;
  if(!norm(row[4])||!norm(row[5])||!Number.isFinite(row[freshCol]))throw Error('営業実績表の'+(i+1)+'行目で担当・名前・戸建真水を確認してください。');
  const x=rep(row[4]);
  x.rows++;x.fresh+=row[freshCol];
  // OP includes phone, mobile, NHK and all of the option columns.
  for(let col=41+gap;col<=61+gap;col++)x.op+=Number(row[col])||0;
  const mapped=gap===1?project(row,legacySale,1):toTochigi(row,gap);
  mapped.E=normalizeName(row[4]);records.push(mapped);
  dates.push(new Date(Date.UTC(1899,11,30)+Math.floor(row[1])*86400000));
 }
 if(!records.length)throw Error('営業の契約行が見つかりません。');
 for(const [i,row] of parsed.cancellations){
  if(i<5||!Number.isFinite(row[1]))continue;
  if(!row[2]||!row[3]||!Number.isFinite(row[legacy?57:61]))throw Error('キャンセルの'+(i+1)+'行目を確認してください。');
  rep(row[2]).cancel+=row[legacy?57:61];
  const item=project(row,legacy?legacyCancel:standardCancel,1);
  item.D=normalizeName(row[2]);cancelRecords.push(item);
 }
 const sourceMonth=Number(norm(parsed.name).match(/(?:^|\D)(\d{1,2})月/)?.[1])||dates[0].getUTCMonth()+1;
 const periodDates=dates.filter(d=>d.getUTCMonth()+1===sourceMonth);
 const years=new Set(periodDates.map(d=>d.getUTCFullYear()));
 if(years.size>1){
  const label=identify(filename),expected=label?.year+(sourceMonth<6?1:0);
  const outliers=dates.flatMap((d,i)=>d.getUTCFullYear()!==expected?[i+6]:[]);
  if(label?.month===sourceMonth&&outliers.length===1&&dates.length>=10&&periodDates.length===dates.length){
   notes.push('栃木PK B'+outliers[0]+' の契約年が対象年と異なります。元の日付を転記したので確認してください。');
   years.clear();years.add(expected);
  }
 }
 if(years.size!==1)throw Error('営業実績表のシート月と契約年月が一致しません。');
 const sum=key=>Object.values(reps).reduce((s,r)=>s+r[key],0);
 return {records,cancelRecords,network,cancelNetwork,notes,reps,rows:records.length,sourceMonth,calendarYear:[...years][0],
  fresh:sum('fresh'),cancel:parsed.cancellations.size?sum('cancel'):null,op:sum('op'),
  lastDay:Math.max(...periodDates.map(d=>d.getUTCDate()))};
}

export function compareTochigi(records,map){
 const keys=['B','E','F','G'],identity=r=>JSON.stringify(keys.map(k=>norm(r[k])));
 const existing=[];
 for(let i=6;i<=137;i++){
  if(!['B','E','F','G'].some(k=>norm(map[k+i])))continue;
  const item=Object.fromEntries(keys.map(k=>[k,map[k+i]]));
  existing.push({id:identity(item),i});
 }
 const count=existing.length;
 let matched=0;
 for(const item of records){
  const index=existing.findIndex(r=>r.id===identity(item));
  if(index!==-1){existing.splice(index,1);matched++;}
 }
 return {count,matched,missing:records.length-matched,extra:count-matched};
}

// One mapping for both discrepancy reporting and annual updates.
export function departmentAmounts(d){
 const rows=['shared','existing','tenant','op','fixed','cancel'].map((k,i)=>[40+i,['シェアド','既存','店子','営業 OP','固定費','キャンセル'][i],d.sales[k]]);
 for(const [area,label,start] of [['tochigi','栃木',53],['koga','古河',59]]){
  d.m[area].forEach((v,i)=>rows.push([start+i,label+'メンテ '+['訪問','時間','延長','OP'][i],v]));
 }
 return rows;
}
export function hasDepartmentData(map,col){
 return [14,15,16,40,41,42,43,44,45,53,54,55,56,59,60,61,62].some(r=>{
  const raw=map?.[col+r];
  return norm(raw)!==''&&(r>=40||Number(raw)!==0);
 });
}
export function differences(d,map,col){
 if(!d||!hasDepartmentData(map,col))return [];
 return [...departmentAmounts(d),[14,'合計',d.overall]].flatMap(([r,label,monthly])=>{
  const v=map[col+r],annual=norm(v)&&Number.isFinite(Number(v))?Number(v):null;
  return annual===monthly?[]:[{label,ref:col+r,monthly,annual}];
 });
}
