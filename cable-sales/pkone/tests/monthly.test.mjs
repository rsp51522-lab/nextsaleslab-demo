import {test} from 'node:test';
import assert from 'node:assert/strict';
import {identify,masterName,masterKey,candidates,folderFiles} from '../inbox.js';
import {prepareImports} from '../sync.js';
import {clearMonthlyValue,createMaster,generateMonths} from '../monthly.js';

const file=(name,data='input')=>new File([data],name);
test('manual selection permits a standard workbook without treating it as approved',()=>{
 for(const name of ['確定.xlsx',masterName]){
  const chosen=candidates([file(name)],2028);
  assert.equal(chosen.length,1);
  assert.equal(chosen[0].kind,'master');
  assert.equal(chosen[0].key,masterKey);
 }
 assert.deepEqual(candidates([{name:'確定.xlsx',webkitRelativePath:'会議/2028/10月/確定.xlsx'}],2028),[]);
 assert.equal(identify('2028.10月確定.xlsx').kind,'confirmed');
});
test('automated scans find only the common format at the root and the relevant report',async()=>{
 const folder=(name,...items)=>({name,kind:'directory',async *values(){yield*items;}});
 const entry=(name,allowed=false)=>({name,kind:'file',getFile(){assert.ok(allowed,name);return file(name);}});
 const name='令和１１年 ２月 ケーブル実績管理表.xls'.normalize('NFD');
 const root=folder('会議',entry(masterName,true),entry('確定.xlsx'),
  folder('2029',folder('2月',entry(name,true),entry(masterName),entry('確定.xlsx'),entry('解約フォローリスト.xlsx'))));
 const files=await folderFiles(root,2028);
 assert.deepEqual(candidates(files,2028).map(e=>e.key),[masterKey,'2028:2:sales']);
});
test('a scan never replaces an explicitly registered format',async()=>{
 const result=await prepareImports([file(masterName,'other')],2028,{
  readItem:async key=>key===masterKey?file(masterName):null,
  loadBook:()=>assert.fail('already registered')
 });
 assert.deepEqual(result.pending,[]);
 assert.deepEqual(result.notes,[]);
});
test('remove monthly inputs across all eight tabs, leaving headings and price rows',()=>{
 const cells=[
  ['実績','F',64,true],['実績','F',69,false],
  ['栃木PK','B',6,true],['栃木PK','H',137,true],['栃木PK','AD',147,false],
  ['栃木PK','E',201,true],['栃木PK','F',3,false],
  ['古河 PK','I',82,true],['古河 PK','G',146,true],
  ['栃木キャン','F',5,true],['栃木キャン','AQ',55,true],
  ['古河キャン','E',124,true],['古河キャン','BQ',150,true],
  ['栃木メンテ','F',37,true],['栃木メンテ','A',37,false],
  ['古河サポート (2)','D',35,true],['古河サポート (2)','C',35,false],
  ['Sheet1','A',3,true]
 ];
 for(const [name,col,row,expected] of cells)assert.equal(clearMonthlyValue(name,col,row),expected,name+' '+col+row);
 assert.throws(()=>clearMonthlyValue('unknown','A',1),/未対応/);
});
test('wrong workbook layouts cannot replace a reusable format',async()=>{
 await assert.rejects(createMaster(null,async()=>({sheets:{実績:{},栃木PK:{}}})),/8シート/);
});
test('generation waits for a format and never uses an approved month as a blank template',async()=>{
 const result=await generateMonths({fy:2028,months:[6,7],keys:new Set(['2028:6:sales','2028:6:confirmed']),
  readItem:()=>assert.fail('no format'),writeItem:()=>assert.fail('no writes')});
 assert.equal(result.generated.size,0);
 assert.equal(result.errors.size,0);
});
test('identical files reuse the saved draft, changed inputs invalidate it, wrong months are isolated',async()=>{
 const format=file(masterName),report=file('report.xls');
 const hash=async input=>Buffer.from(await crypto.subtle.digest('SHA-256',await input.arrayBuffer())).toString('hex');
 const saved={version:['sales2',await hash(new Blob(['[]'])),await hash(format),await hash(report)].join('/'),data:new ArrayBuffer(4)};
 const store=new Map([[masterKey,format],['2028:2:sales',report],['2028:2:generated',saved],['2028:3:sales',report]]);
 const refresh=()=>generateMonths({fy:2028,months:[2,3],keys:new Set(store.keys()),
  readItem:async key=>store.get(key),writeItem:()=>assert.fail('no writes'),
  parseReport:async()=>({calendarYear:2028,sourceMonth:2})});
 const result=await refresh();
 assert.equal(result.generated.get(2),saved);
 assert.match(result.errors.get(3),/対象年月/);
 store.set('2028:2:sales',file('report.xls','revision'));
 assert.match((await refresh()).errors.get(2),/対象年月/);
 store.set('2028:2:sales',report);
 store.set(masterKey,file(masterName,'revision'));
 assert.match((await refresh()).errors.get(2),/対象年月/);
});
