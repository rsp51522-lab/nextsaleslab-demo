import {test} from 'node:test';
import assert from 'node:assert/strict';
import {salesDisplay} from '../sales-preview.js';
import {maintenanceMonth} from '../maintenance.js';
import {departmentMonth,monthlyTarget,selectedMonth} from '../dashboard.js';

function month(dept={},summary,annualPt=0){
 return departmentMonth({dept,col:'K',summary,annualPt,maintenanceRecord:maintenanceMonth(dept,'K')});
}
function display(current,{amount,result,confirmed}={}){
 const preview={sales:{total:amount},counts:{result},reps:{}};
 for(const name of Object.keys(salesDisplay({}).reps))preview.reps[name]={details:[]};
 const {kpis}=salesDisplay({salesTotal:current.sales,confirmed,preview});
 return selectedMonth(current,kpis);
}

test('a report alone supplies net sales, progress and net fresh count without confirming the month',()=>{
 const current=month({K14:'0',K15:'0',K16:'0',K75:'0'}),before=structuredClone(current);
 const v=display(current,{amount:900000,result:17});
 assert.equal(v.total,900000);
 assert.equal(v.progress,20);
 assert.equal(v.difference,-3600000);
 assert.equal(v.fresh,17);
 assert.ok(v.salesPreview&&v.freshPreview&&v.provisional&&v.partial);
 assert.equal(v.pt,null);
 assert.equal(v.maintenance,null);
 assert.deepEqual(current,before);
});
test('confirmed sales and both maintenance areas replace preview and stale totals',()=>{
 const current=month({K14:555,K15:4384500,K16:999,K53:42000,K56:10500,K59:63000},undefined,35);
 const confirmed={sales:{total:4384500},counts:{result:29}};
 const v=display(current,{amount:4000000,result:30,confirmed});
 assert.equal(v.total,monthlyTarget);
 assert.equal(v.progress,100);
 assert.equal(v.difference,0);
 assert.equal(v.fresh,29);
 assert.equal(v.pt,27.5);
 assert.equal(v.maintenance,115500);
 assert.ok(!v.provisional&&!v.salesPreview&&!v.freshPreview);
});
test('maintenance alone does not block a sales preview with formula zeroes',()=>{
 const current=month({K15:0,K16:420000,K53:210000,K59:210000});
 const v=display(current,{amount:4800000,result:42});
 assert.equal(v.sales,4800000);
 assert.equal(v.total,5220000);
 assert.equal(v.pt,100);
 assert.equal(v.progress,116);
 assert.equal(v.difference,720000);
 assert.ok(v.provisional&&!v.partial);
 const only=display(current);
 assert.equal(only.total,420000);
 assert.equal(only.fresh,null);
 assert.equal(only.sales,null);
 assert.ok(only.partial);
});
test('explicit zeroes are valid and take priority over preview',()=>{
 const current=month({K15:0,K40:0,K53:0,K59:0});
 const v=display(current,{amount:500000,result:9,confirmed:{sales:{total:0},counts:{result:0}}});
 assert.equal(v.total,0);
 assert.equal(v.progress,0);
 assert.equal(v.difference,-monthlyTarget);
 assert.equal(v.pt,0);
 assert.equal(v.fresh,0);
 assert.ok(!v.provisional);
});
test('fresh counts and points are independent of amounts and only appear if known',()=>{
 const v=display(month({},undefined,12.5),{result:7});
 assert.equal(v.fresh,7);
 assert.equal(v.pt,12.5);
 for(const key of ['sales','maintenance','total','progress','difference'])assert.equal(v[key],null);
 const empty=display(month({K14:0,K15:0,K16:0,K75:0}));
 for(const key of ['sales','maintenance','total','progress','difference','fresh','pt'])assert.equal(empty[key],null);
});
test('monthly-only amounts are added once and never taken from the overall cache',()=>{
 const summary={overall:123,sales:4050000,maintenance:840000,fresh:14};
 const v=display(month({},summary));
 assert.equal(v.total,4890000);
 assert.equal(v.pt,200);
 assert.equal(v.fresh,14);
 assert.equal(v.difference,390000);
});
test('errors in maintenance amounts are flagged without publishing a misleading sum',()=>{
 const v=display(month({K53:'#REF!',K59:42000},undefined,42),{amount:800000,result:9});
 assert.ok(v.invalidMaintenance);
 assert.equal(v.total,null);
 assert.equal(v.progress,null);
 assert.equal(v.pt,null);
 assert.equal(v.fresh,9);
});
