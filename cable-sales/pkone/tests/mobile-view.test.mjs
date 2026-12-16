import {test} from 'node:test';
import assert from 'node:assert/strict';
import {annualBreakdown,salesMonth,salesPreview} from '../sales-preview.js';
import {packMonth,readMobile,mobileFile,needsConfirmation} from '../mobile-view.js';

function dept(col='E',month=6){
 return {D40:'シェアド',D41:'既存',D42:'店子',D43:'ＯＰ',D44:'他',D45:'キャンセル',D79:'シェアド',
  [col+'1']:month+'月',[col+'40']:50,[col+'41']:20,[col+'42']:0,[col+'43']:15,[col+'44']:80,[col+'45']:20,[col+'79']:0};
}
const viewFor=(month,options={})=>salesMonth({month,annual:{sheets:{}},normalizeName:n=>n,...options});
const area={amounts:[null,0,70,20],counts:[null,0,1.25,1]};
const record={tochigi:area,koga:area};
const preview=salesPreview({calendarYear:2026,sourceMonth:12,records:[{E:'浅野',M:2,customer:'PRIVATE'}],
 cancelRecords:[],cancel:0,fresh:2,reps:{浅野:{fresh:2,cancel:0,op:0}}},2026,12,[{col:'M',price:1234}]);
const december=()=>packMonth({month:12},null,viewFor(12,{preview}),preview);
function june(){
 const confirmed={sales:{total:147,shared:9},counts:{result:0,gain:1},
  opDetails:{rows:{浅野:[0,null]},total:[0,null]}};
 const view=viewFor(6,{annual:{sheets:{部署売上:{map:dept()}}},confirmed,salesTotal:145});
 return packMonth({month:6,sales:145,maintenance:180,actual:325,pt:180/4200},record,view,null);
}
test('annual category fallback matches the month and row labels, including zeroes and cancellation',()=>{
 for(const [month,col] of [[6,'E'],[1,'L'],[5,'P']]){
  const map=dept(col,month),value=annualBreakdown(map,month);
  assert.equal(value.sales.total,145);
  assert.equal(value.sales.tenant,0);
  assert.equal(value.counts.shared,0);
  assert.equal(annualBreakdown({...map,[col+'1']:'2月'},month),null);
  assert.equal(annualBreakdown({...map,D40:'別項目'},month).sales.shared,undefined);
  assert.equal(annualBreakdown({...map,[col+'42']:''},month).sales.total,null);
 }
 assert.equal(annualBreakdown({E1:'6月',D40:'シェアド',E15:0},6),null);
});
test('monthly detail has priority and retains the annual KPI, OP errors, missing cells and area hours',()=>{
 const file=readMobile(mobileFile(2026,{6:june(),12:december(),1:june(),5:june()},record));
 assert.deepEqual(file.present,[6,12,1,5]);
 assert.equal(file.months[7],undefined);
 assert.deepEqual(file.nextJune,record);
 const {view,row,record:areas}=file.months[6];
 assert.deepEqual(areas,record);
 assert.equal(row.sales,145);
 assert.equal(view.groups[0].amount.value,9);
 assert.equal(view.kpis[1].value,0);
 assert.equal(view.different,true);
 assert.equal(view.confirmed,true);
 assert.deepEqual(view.ops.rows.浅野,[0,null,undefined,undefined,undefined,undefined]);
});
test('a report-only preview travels without customers, staff labels, filenames, prices or confirmed revenue',()=>{
 const text=mobileFile(2026,{12:december()});
 assert.doesNotMatch(text,/PRIVATE|浅野|\.xls|records|rates/);
 assert.ok(!JSON.stringify(JSON.parse(text).months).includes('1234'));
 const item=readMobile(text).months[12];
 assert.equal(item.row.actual,null);
 assert.equal(item.row.sales,null);
 assert.equal(item.record,null);
 assert.equal(item.view.confirmed,false);
 assert.deepEqual(item.view.kpis.map(x=>x.value),[2468,2,2]);
 assert.equal(item.view.kpis[0].preview,true);
 assert.equal(item.view.reps.浅野.op,0);
 assert.equal(item.view.opMarks.浅野[0],true);
});
test('older, partial and downgraded files need confirmation',()=>{
 const prior=readMobile(mobileFile(2026,{6:june(),12:december()}));
 for(const change of [f=>f.created--,f=>delete f.months[6],f=>f.months[6].view.confirmed=false,
   f=>f.months[12].view.kpis[0].value=null]){
  const next=structuredClone(prior);change(next);
  assert.ok(needsConfirmation(prior,next));
 }
 assert.equal(needsConfirmation(prior,structuredClone(prior)),false);
});
test('reject invalid files, including data in number fields and unrecognized months, before storage',()=>{
 const text=mobileFile(2026,{6:june(),12:december()});
 assert.throws(()=>mobileFile(2026,{}));
 for(const change of [f=>f.year=0,f=>f.format='other',f=>f.months[13]=june(),f=>f.months[6].areas.pop(),
  f=>f.months[6].staff[0][0][0]='<script>',f=>f.months[12].options[0][0]=[2,4],f=>f.months[12].totals[1]=100]){
  const file=JSON.parse(text);change(file);
  assert.throws(()=>readMobile(JSON.stringify(file)),/開けません/);
 }
});
