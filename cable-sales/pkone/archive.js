import {fiscalMonths} from './maintenance.js?v=20261214-1';

export function slots(year){
 const result=[{key:year+':annual',kind:'annual',path:year+'/annual/'}];
 for(const month of fiscalMonths)for(const kind of ['sales','confirmed']){
  result.push({key:year+':'+month+':'+kind,kind,month,path:year+'/'+String(month).padStart(2,'0')+'/'+kind+'/'});
 }
 return result;
}

export async function backupFiles(year,readItem){
 const zip=new JSZip();
 for(const {key,path} of slots(year)){
  const file=await readItem(key);
  if(file)zip.file(path+file.name,await file.arrayBuffer());
 }
 if(!Object.keys(zip.files).length)throw Error('保管済みのファイルがありません。');
 return zip.generateAsync({type:'blob',compression:'DEFLATE'});
}

// Validate before opening the single write transaction. A restore never replaces an existing file.
export async function readBackup(file,year,existing,validate){
 const zip=await JSZip.loadAsync(await file.arrayBuffer(),{checkCRC32:true});
 const paths=Object.keys(zip.files).filter(path=>!zip.files[path].dir);
 const pending=[];
 let found=0;
 for(const slot of slots(year)){
  const matches=paths.filter(path=>path.startsWith(slot.path));
  if(matches.length>1)throw Error('同じ月・種類のファイルが複数あります。');
  if(!matches.length)continue;
  found++;
  if(existing.has(slot.key))continue;
  const name=matches[0].slice(slot.path.length);
  if(name.includes('/')||!(slot.kind==='sales'?/\.xls$/i:/\.xlsx$/i).test(name))throw Error('バックアップのファイル名を確認してください。');
  const data=await zip.file(matches[0]).async('arraybuffer');
  const picked=new File([data],name);
  await validate(slot.kind,picked,slot.month,year);
  pending.push([slot.key,{kind:'pkone-file-bytes-v1',name,type:picked.type,lastModified:picked.lastModified,data}]);
 }
 if(!found)throw Error(year+'年度のPKONEバックアップが見つかりません。年度を確認してください。');
 return pending;
}

export function storeMissing(db,pending){
 return new Promise((resolve,reject)=>{
  const tx=db.transaction('items','readwrite'),store=tx.objectStore('items');
  for(const [key,item] of pending)store.add(item,key);
  tx.oncomplete=()=>resolve();
  tx.onabort=()=>reject(tx.error||Error('復元を中断しました。'));
 });
}

export function archiveStatus(year,keys,selected){
 const has=(n,kind)=>keys.has(year+':'+n+':'+kind);
 const count=kind=>fiscalMonths.filter(n=>has(n,kind)).length;
 const cells=fiscalMonths.map(n=>{
  const sales=has(n,'sales'),confirmed=has(n,'confirmed');
  const state=sales&&confirmed?'保管済':sales?'①のみ':confirmed?'②のみ':'未保管';
  return '<button type="button" data-month="'+n+'" class="'+(sales&&confirmed?'complete':sales||confirmed?'partial':'missing')+'" aria-pressed="'+(selected===n)+'">'+n+'月<span>'+state+'</span></button>';
 }).join('');
 return {cells,summary:year+'年度の保管状況　① 営業 '+count('sales')+'/12　② 確定 '+count('confirmed')+'/12　③ 年間 '+(keys.has(year+':annual')?'保管済':'未保管')};
}
