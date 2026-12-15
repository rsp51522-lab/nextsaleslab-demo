import {test} from 'node:test';
import assert from 'node:assert/strict';
import {identify,candidates,folderFiles,snapshot,toTochigi,compareTochigi,differences,hasDepartmentData} from '../inbox.js';
import {prepareImports} from '../sync.js';
import {validateTemplate} from '../draft.js';

const mail='令和９年１月　ケーブルテレビ実績管理表';
const report=(body='x',time=1)=>new File([body],mail+'.xls',{lastModified:time});
test('NFD Mac names, calendar January and received date in Japanese time',()=>{
 const item=identify((mail+'_20270109220000-14.xls').normalize('NFD'));
 assert.deepEqual(item,{kind:'sales',year:2026,month:1,received:Date.UTC(2027,0,9,13)});
 assert.equal(identify('2026.6月確定.xlsx').year,2026);
 assert.equal(identify('2027.5月ひな形.xlsx').year,2026);
 assert.equal(identify('2026年.xlsx').kind,'annual');
 for(const name of ['2026.6月_未確定.xlsx','2026.6月解約フォロー.xlsx','~$2026.6月確定.xlsx','2026.0月確定.xlsx',mail+'.xlsm'])assert.equal(identify(name),null);
});
test('only latest cumulative report per fiscal month and type',()=>{
 const files=[report('a',1),report('abc',4),report('ab',3),new File(['x'],'2027.1月確定.xlsx'),new File(['x'],'2027年.xlsx')];
 const matches=candidates(files,2026);
 assert.equal(matches.length,2);
 assert.equal(matches[0].file.size,3);
 assert.equal(matches[0].key,'2026:1:sales');
 assert.equal(matches[1].key,'2026:1:confirmed');
});
test('folder traversal skips unrelated folders and attachments',async()=>{
 const dir=(name,...children)=>({name,kind:'directory',async *values(){yield*children;}});
 const ignored={name:'解約一覧.xlsx',kind:'file',getFile(){assert.fail('unexpected read');}};
 const file={kind:'file',name:mail+'.xls',getFile:()=>report()};
 const root=dir('会議',dir('2027',dir('1月',file,ignored)),dir('個人',file),dir('2025',file));
 assert.equal((await folderFiles(root,2026)).length,1);
});
test('mapping skips unused network columns and keeps computed columns free',()=>{
 const row=[];
 for(const i of [1,37,40,42,43,44,47,57,63,64,65,66,67,68,69])row[i]=i;
 assert.deepEqual(toTochigi(row),{B:1,AL:37,AM:40,AO:42,AP:43,AQ:44,AT:47,BD:57,BJ:63,BM:66,BN:67});
 row[38]=1;assert.throws(()=>toTochigi(row),/未対応/);
});
function salesSheet(gap){
 const head={1:'契約日',4:'担当',5:'名前',10:'TV',25:'NET',
  [41+gap]:'電話',[45+gap]:'ＮＨＫ',[62+gap]:'戸建真水合計',[63+gap]:'マンション真水合計'};
 const detail={1:46388,4:'A',5:'サンプル',37:1,[38+gap]:2,[39+gap]:3,[40+gap]:4,
  [41+gap]:5,[42+gap]:6,[43+gap]:7,[44+gap]:8,[45+gap]:9,[60+gap]:10,[61+gap]:11,
  [62+gap]:12,[63+gap]:13,[64+gap]:14,[65+gap]:15,[66+gap]:16,[67+gap]:'備考'};
 return {name:'1月',cells:new Map([[2,head],[5,detail]]),
  cancellations:new Map([[5,{1:46388,2:'A',3:'サンプル',61:1}]])};
}
test('AP and AR versions produce the same counts and 栃木PK inputs without overwriting formulas',()=>{
 const result=snapshot(salesSheet(0),s=>s);
 assert.deepEqual(result,snapshot(salesSheet(2),s=>s));
 assert.deepEqual([result.rows,result.fresh,result.op,result.cancel],[1,12,56,1]);
 assert.deepEqual(result.records,[{B:46388,E:'A',F:'サンプル',AL:1,AM:2,AN:3,AO:4,
  AP:5,AQ:6,AR:7,AS:8,AT:9,BI:10,BJ:11,BM:14,BN:15}]);
});
test('mixed headers and missing totals fail before a wrong value can be used',()=>{
 for(const [i,ref] of [[45,'AT'],[62,'BK'],[63,'BL']]){
  const data=salesSheet(0);
  delete data.cells.get(2)[i];
  assert.throws(()=>snapshot(data,s=>s),new RegExp(ref+'列'));
 }
 const both=salesSheet(2);
 both.cells.get(2)[41]='電話';
 assert.throws(()=>snapshot(both,s=>s),/AP列とAR列/);
 const missing=salesSheet(0);
 delete missing.cells.get(5)[62];
 assert.throws(()=>snapshot(missing,s=>s),/戸建真水/);
 const padded=salesSheet(2);
 padded.cells.get(5)[39]=1;
 assert.throws(()=>snapshot(padded,s=>s),/AM・AN列/);
});
test('contract match does not depend on row number, preserves repeated customers',()=>{
 const item={B:45600,E:'担当A',F:'サンプル',G:'エリア'};
 const result=compareTochigi([item,item],{B20:45600,E20:'担当Ａ',F20:item.F,G20:item.G,B21:45600,E21:'担当B',F21:item.F,G21:item.G});
 assert.deepEqual(result,{count:2,matched:1,missing:1,extra:1});
});
test('source requires expected columns and separates missing cancellation data from zero',()=>{
 const header={1:'契約日',4:'担当',5:'名前',10:'TV',25:'NET',43:'電話',47:'NHK',64:'戸建真水合計',65:'マンション真水合計'};
 const sample={name:'1月',cells:new Map([[2,header],[5,{1:46388,4:'A',5:'サンプル',64:2}]]),cancellations:new Map()};
 const result=snapshot(sample,s=>s);
 assert.equal(result.fresh,2);assert.equal(result.cancel,null);assert.equal(result.calendarYear,2027);
 sample.cancellations.set(5,{1:46388,2:'A',3:'サンプル',61:1});
 assert.equal(snapshot(sample,s=>s).cancel,1);
 delete header[43];assert.throws(()=>snapshot(sample,s=>s),/AR列/);
});
test('a partially entered department month or explicit zero stays protected',()=>{
 assert.equal(hasDepartmentData({F14:'0',F15:'0'},'F'),false);
 assert.equal(hasDepartmentData({F40:'0'},'F'),true);
 assert.equal(hasDepartmentData({F45:'20'},'F'),true);
 const d={overall:90,sales:{shared:100,existing:0,tenant:0,op:0,fixed:0,cancel:10},m:{tochigi:[0,0,0,0],koga:[0,0,0,0]}};
 const map={F14:'89',F40:'100',F45:'11',F62:'0'};
 assert.deepEqual(differences(d,map,'F').filter(x=>x.annual!==null).map(x=>x.ref),['F45','F14']);
});
test('repeat, older, smaller and invalid reports cannot replace stored data',async()=>{
 const options={readItem:async()=>report('xx',3),validate:async()=>{},parseReport:async file=>({rows:file.size,lastDay:1})};
 for(const source of [report('xx',5),report('ab',1),report('a',4)]){
  assert.equal((await prepareImports([source],2026,options)).pending.length,0);
 }
 assert.equal((await prepareImports([report('abc',5)],2026,options)).pending.length,1);
 options.validate=async()=>{throw Error('invalid');};
 assert.equal((await prepareImports([report('abc',5)],2026,options)).pending.length,0);
});
test('manual annual and monthly entries require explicit replacement',async()=>{
 for(const name of ['2026年.xlsx','2027.1月確定.xlsx']){
  const result=await prepareImports([new File(['new'],name)],2026,{readItem:async()=>new File(['old'],name),validate:async()=>{}});
  assert.equal(result.pending.length,0);
  assert.match(result.notes[0],/保管済み/);
 }
});
test('nonempty and misaligned templates are rejected',()=>{
 const map={B3:'契約日',E3:'担当',F3:'名前',K3:'TV',Z3:'NET',AP3:'電話',AT3:'NHK',BK3:'戸建真水合計',BL3:'マンション真水合計',BK6:'0'};
 const book={sheets:{栃木PK:{map},実績:{},栃木キャン:{}}};
 validateTemplate(book);
 map.F137='X';assert.throws(()=>validateTemplate(book),/F137/);
 delete map.F137;delete map.AP3;assert.throws(()=>validateTemplate(book),/AP3/);
});
