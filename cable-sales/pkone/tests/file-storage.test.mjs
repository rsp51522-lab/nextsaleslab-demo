import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import vm from 'node:vm';

for (const filename of ['app-20260930-1825.js','app.js']) {
 const source=await readFile(new URL(`../${filename}`,import.meta.url),'utf8');
 const helpers=source.slice(source.indexOf('function readItem('),source.indexOf('function deleteItem('));
 function setup() {
  const records=new Map();
  const db={transaction() {
   const tx={objectStore:()=>({
    get(key) {const req={};queueMicrotask(()=>{req.result=structuredClone(records.get(key));req.onsuccess();});return req;},
    put(value,key) {records.set(key,structuredClone(value));queueMicrotask(()=>tx.oncomplete());}
   })};
   return tx;
  }};
  const context=vm.createContext({db,File,Blob,Date,Error,Promise,DOMException});
  vm.runInContext(`${helpers};this.storage={readItem,writeItem,fileBytes};`,context);
  return {records,...context.storage};
 }
 test(`${filename}: files persist as owned bytes with metadata`,async()=>{
  const store=setup(),data=new Uint8Array([0,255,80,75,3,4]);
  const file=new File([data],'2026年.xlsx',{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',lastModified:123});
  await store.writeItem('2026:annual',file);
  const record=store.records.get('2026:annual');
  assert.equal(record.kind,'pkone-file-bytes-v1');
  assert.ok(record.data instanceof ArrayBuffer);
  file.arrayBuffer=async()=>{throw new DOMException('The object can not be found here.','NotFoundError');};
  const restored=await store.readItem('2026:annual');
  assert.equal(restored.name,file.name);assert.equal(restored.type,file.type);assert.equal(restored.lastModified,123);
  assert.deepEqual(new Uint8Array(await restored.arrayBuffer()),data);
 });
 test(`${filename}: legacy Files and ordinary settings remain readable`,async()=>{
  const store=setup(),file=new File(['old'],'old.xls');store.records.set('old',file);
  assert.equal(await (await store.readItem('old')).text(),'old');
  const selection={year:2026,month:11};await store.writeItem('selection',selection);
  assert.deepEqual(await store.readItem('selection'),selection);assert.equal(await store.readItem('missing'),undefined);
 });
 test(`${filename}: unreadable files name the file and recovery action`,async()=>{
  const store=setup();
  for(const name of ['NotFoundError','NotReadableError'])await assert.rejects(store.fileBytes({name:'2026年.xlsx',arrayBuffer:async()=>{throw new DOMException('failed',name);}}),/2026年.xlsx.*もう一度/);
  const error=new Error('unrelated');await assert.rejects(store.fileBytes({arrayBuffer:async()=>{throw error;}}),e=>e===error);
 });
}
