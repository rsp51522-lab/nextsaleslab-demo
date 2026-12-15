import {test} from 'node:test';
import assert from 'node:assert/strict';
import {salesPreview,salesDisplay} from '../sales-preview.js';

const rates=[{col:'M',price:100},{col:'AR',price:20},{col:'AS',price:30},{col:'BF',price:5}];
function example(){
 return {sourceMonth:12,calendarYear:2026,records:[{E:'小林',M:1,AQ:1,BD:2},{E:'浅野',M:2,AP:1}],
  cancelRecords:[{D:'浅野',K:1,AQ:1}],cancel:1,fresh:3,
  reps:{小林:{fresh:1,cancel:0,op:3},浅野:{fresh:2,cancel:1,op:1}}};
}
const previewOf=r=>salesPreview(r,2026,12,rates);
test('the report alone supplies net KPI, gross category counts, OP detail and per-person net sales',()=>{
 const preview=previewOf(example());
 const v=salesDisplay({preview});
 assert.deepEqual(v.kpis.map(x=>x.value),[230,2,3]);
 assert.deepEqual(v.reps.浅野.net,{value:90,preview:true});
 assert.equal(v.reps.小林.net.value,140);
 assert.equal(v.reps.浅野.result.value,1);
 assert.equal(v.reps.小林.fresh.value,1);
 assert.equal(v.reps.遠藤.result.value,0);
 assert.deepEqual(v.ops.total,[2,2,0,0,0,0]);
 assert.deepEqual(v.ops.rows.小林,[1,2,0,0,0,0]);
 assert.equal(v.groups.find(g=>g.key==='op').count.value,4);
 assert.equal(v.groups.find(g=>g.key==='cancel').amount.value,130);
 assert.equal(v.groups.find(g=>g.key==='fixed').amount.value,undefined);
});
test('never reuse a different month, with the January fiscal boundary checked',()=>{
 const r=example();assert.equal(salesPreview(r,2026,11,rates),null);
 r.sourceMonth=1;
 assert.equal(salesPreview(r,2026,1,rates),null);
 assert.equal(salesPreview(r,2025,1,rates).sales.total,230);
 assert.equal(salesDisplay({preview:null}).groups.length,0);
});
test('annual and monthly zeroes survive, including mixed OP sources and invalid entries',()=>{
 const preview=previewOf(example());
 const inputs={preview,salesTotal:0,personal:{rows:{浅野:{fresh:0,result:0,cancel:0}}},
  confirmed:{repNetSales:{浅野:0},repCounts:{小林:{fresh:0,cancel:0,result:0}},sales:{total:900,fixed:0,op:0},counts:{op:0}},
  opDetails:{rows:{浅野:[0,undefined,null]},total:[undefined,undefined,null]}};
 const before=structuredClone(inputs),v=salesDisplay(inputs);
 assert.deepEqual(v.kpis[0],{value:0,preview:false});
 assert.deepEqual(v.reps.浅野.net,{value:0,preview:false});
 assert.equal(v.reps.浅野.fresh.value,0);
 assert.equal(v.reps.小林.result.value,0);
 assert.equal(v.groups.find(g=>g.key==='op').amount.value,0);
 assert.equal(v.ops.total[0],1);assert.equal(v.ops.total[2],null);
 assert.equal(v.opMarks.浅野[0],undefined);assert.equal(v.opMarks.小林[0],true);
 assert.deepEqual(inputs,before);
});
test('missing cancellations or prices never turn into a fabricated zero net',()=>{
 const r=example();r.cancel=null;r.cancelRecords=[];
 const v=salesDisplay({preview:previewOf(r)});
 assert.ok(v.kpis[0].value==null);assert.ok(v.kpis[1].value==null);
 assert.equal(v.kpis[2].value,3);assert.ok(v.reps.浅野.cancel.value==null);
 const noPrice=salesPreview(example(),2026,12,[]);
 assert.equal(noPrice.sales.total,undefined);assert.equal(noPrice.reps.浅野.fresh,2);
 const missing=salesPreview(example(),2026,12,rates.slice(0,-1));
 assert.equal(missing.missing.length,1);assert.equal(missing.sales.total,220);
});
test('confirmed results remain unchanged when ① has changed',()=>{
 const d={sales:{total:303,existing:13},counts:{result:10,gain:12,existing:6},
  repNetSales:{浅野:91},repCounts:{浅野:{result:4,fresh:5,cancel:1}}};
 const v=salesDisplay({preview:previewOf(example()),confirmed:d});
 assert.deepEqual(v.kpis.map(x=>x.value),[303,10,12]);
 assert.ok(v.kpis.every(x=>!x.preview));
 assert.equal(v.reps.浅野.net.value,91);assert.equal(v.reps.浅野.result.value,4);
 assert.equal(v.reps.小林.net.value,140);
});
