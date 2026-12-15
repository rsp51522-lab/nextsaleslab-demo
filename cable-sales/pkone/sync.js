import {candidates,folderFiles,identify} from './inbox.js?v=closing1';
import {validateTemplate} from './draft.js?v=closing1';
import {createMaster} from './monthly.js?v=closing1';

const $=selector=>document.querySelector(selector);
const folderKey='pkone:inbox-directory';
const titles={sales:'営業',confirmed:'確定',annual:'年間',template:'ひな形',master:'共通書式'};
const sameBytes=(left,right)=>{
 const a=new Uint8Array(left),b=new Uint8Array(right);
 return a.length===b.length&&a.every((v,i)=>v===b[i]);
};

// The source is cumulative. Never append a report to a previous report.
export async function prepareImports(files,year,{readItem,validate,parseReport,loadBook}){
 const pending=[],notes=[],available=candidates(files,year);
 for(const slot of available){
  const {key,kind,file,month,time}=slot;
  const label=(month?month+'月':'')+titles[kind];
  try{
   if(!file.size||file.size>32*1024*1024)throw Error('ファイルサイズを確認してください。');
   const original=kind==='annual'?await readItem(year+':original'):null;
   const stored=original||await readItem(key);
   if(kind==='master'&&stored)continue;
   const input=kind==='master'?await createMaster(file,loadBook):file;
   const data=await input.arrayBuffer();
   if(stored&&sameBytes(data,await stored.arrayBuffer()))continue;
   const picked=new File([data],input.name,{type:input.type,lastModified:time});
   if(kind==='template')validateTemplate(await loadBook(picked,['栃木PK','栃木キャン','実績']));
   else if(kind!=='master')await validate(kind,picked,month,year,true);
   if(stored){
    if(kind!=='sales'){
     notes.push(label+'は保管済みです。差し替えは個別に選択してください。');continue;
    }
    const previous=await parseReport(stored),incoming=await parseReport(picked);
    const priorTime=identify(stored.name)?.received||stored.lastModified;
    if(incoming.rows<previous.rows||incoming.lastDay<previous.lastDay||
       (time<=priorTime&&incoming.lastDay===previous.lastDay)){
     notes.push(label+'は古い版または件数減のため保留しました。');continue;
    }
   }
   pending.push({key,label,kind,month,time,record:{kind:'pkone-file-bytes-v1',name:input.name,type:input.type,lastModified:time,data}});
  }catch(e){notes.push(label+'　'+e.message);}
 }
 return {pending,notes,found:available.length};
}

export function setupInbox({db,year,month,run,readItem,writeItem,validate,loadBook,parseReport,refresh,active}){
 let root=null,lastScan='',checking=false;
 const status=$('#sync-status');
 const say=(text,error=false)=>{status.textContent=text;status.classList.toggle('problem',error);};
 const button=$('#connect-folder'),scan=$('#check-folder'),stop=$('#forget-folder');
 function controls(){
  button.textContent=root?'フォルダを変更':window.showDirectoryPicker?'会議フォルダを連携':'フォルダを取り込む';
  scan.hidden=stop.hidden=!root;
 }
 function signatureOf(files,fy){
  const items=candidates(files,fy).map(s=>[s.key,s.file.name,s.file.lastModified,s.file.size]);
  return JSON.stringify([fy,...items.sort()]);
 }
 async function take(files,automatic=false){
  const fy=Number(year.value);
  const {pending,notes,found}=await prepareImports(files,fy,{readItem,validate,loadBook,parseReport});
  if(!found)notes.push(fy+'年度の対象ファイルがありません。年度とファイル名を確認してください。');
  if(pending.length){
   const latest=pending.filter(x=>x.month&&x.kind!=='template').sort((a,b)=>b.time-a.time)[0];
   const selection=!automatic&&latest?{year:fy,month:latest.month}:null;
   await new Promise((resolve,reject)=>{
    const tx=db.transaction('items','readwrite'),store=tx.objectStore('items');
    for(const {key,kind,record} of pending){
     if(kind==='sales')store.put(record,key);
     else store.add(record,key);
    }
    if(selection)store.put(selection,'selection');
    tx.oncomplete=resolve;
    tx.onabort=()=>reject(tx.error||Error('保管を中断しました。'));
   });
   if(selection)month.value=String(selection.month);
   await refresh();
   notes.unshift(pending.map(p=>p.label).join('・')+'を取り込みました。');
  }
  const summary=notes.join(' ')||'変更はありません。';
  say((root?'連携中「'+root.name+'」　':'')+summary,notes.length>Number(pending.length>0));
 }
 async function check(automatic=false){
  if(!root||checking||active()||document.hidden&&automatic)return;
  checking=true;
  try{
   const permission=automatic?await root.queryPermission({mode:'read'}):await root.requestPermission({mode:'read'});
   if(permission!=='granted'){say('「今すぐ確認」でフォルダの読み取りを許可してください。',true);return;}
   const source=root,fy=Number(year.value),files=await folderFiles(source,fy);
   if(source!==root||fy!==Number(year.value)||active())return;
   const signature=signatureOf(files,fy);
   if(automatic&&lastScan===signature)return;
   await run(async()=>{await take(files,automatic);lastScan=signature;});
  }catch(e){say('フォルダを確認できません。連携し直してください。'+e.message,true);}
  finally{checking=false;}
 }
 button.onclick=async()=>{
  if(!window.showDirectoryPicker){$('#folder-once').click();return;}
  try{
   const selected=await window.showDirectoryPicker({mode:'read',id:'pkone-inbox'});
   await writeItem(folderKey,selected);
   root=selected;lastScan='';controls();await check();
  }catch(e){if(e.name!=='AbortError')say('フォルダを連携できません。ファイルをまとめて選択できます。',true);}
 };
 scan.onclick=()=>check();
 stop.onclick=()=>run(async()=>{
  await writeItem(folderKey,null);root=null;lastScan='';controls();say('連携を解除しました。保管済みのファイルは残っています。');
 });
 for(const id of ['#folder-once','#batch-files']){
  $(id).onchange=e=>{
   const files=Array.from(e.target.files);e.target.value='';
   if(files.length)run(()=>take(files));
  };
 }
 controls();
 readItem(folderKey).then(handle=>{
  if(handle&&!root){root=handle;controls();check(true);}
 }).catch(()=>say('フォルダを再連携してください。',true));
 window.addEventListener('focus',()=>check(true));
 document.addEventListener('visibilitychange',()=>check(true));
 year.addEventListener('change',()=>{lastScan='';setTimeout(()=>check(true),1000);});
 setInterval(()=>check(true),60000);
}
