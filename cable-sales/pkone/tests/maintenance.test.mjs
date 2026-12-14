import test from 'node:test';
import assert from 'node:assert/strict';
import {fiscalMonths,maintenanceMonth,combineMaintenance,maintenancePeriods,maintenanceSection} from '../maintenance.js';
import {slots,archiveStatus} from '../archive.js';
import {readOpDetails} from '../op-details.js';

function record(t,k=0){
 return maintenanceMonth(null,'E',{m:{tochigi:[t,0,0,0],koga:[0,0,0,k]},counts:{tochigi:[2,0,0,0],koga:[0,0,0,3]}});
}
test('months and file slots run June through May, keeping the next June separate',()=>{
 assert.deepEqual(fiscalMonths,[6,7,8,9,10,11,12,1,2,3,4,5]);
 const entries=slots(2030);
 assert.equal(new Set(entries.map(slot=>slot.key)).size,25);
 assert.equal(entries.at(-1).key,'2030:5:confirmed');
 const state=archiveStatus(2030,new Set(['2030:6:sales','2031:6:confirmed','2030:5:sales','2030:5:confirmed']),6);
 assert.match(state.summary,/営業 2\/12.*確定 1\/12/);
 assert.match(state.cells,/6月<span>①のみ/);
 assert.match(state.cells,/5月<span>保管済/);
});
test('half-year boundaries and fiscal total never reuse the opening June',()=>{
 const months=Object.fromEntries(fiscalMonths.map(n=>[n,record(n)]));
 const periods=maintenancePeriods(2030,months,record(60));
 assert.deepEqual(periods.map(p=>combineMaintenance(p[2]).total),[57,75,78]);
 assert.deepEqual(periods.map(p=>combineMaintenance(p[2]).months),[6,6,12]);
 const second=combineMaintenance(maintenancePeriods(2030,months,null)[1][2]);
 assert.equal(second.months,5);
 assert.equal(second.total,15);
});
test('each PT row follows OP and uses the area amount including OP, with rounding after aggregation',()=>{
 const annual={E53:1000,E54:2200,E55:1000,E56:2100,E59:4200,E60:0,E61:0,E62:0,E85:0,E57:999,E63:999};
 const data=maintenanceMonth(annual,'E',null);
 const html=maintenanceSection('月間','',[data],true);
 assert.match(html,/OP<.*pt-row.*¥1.5pt/);
 assert.match(html,/¥1pt/);
 assert.equal((html.match(/class="pt-row"/g)||[]).length,2);
 assert.equal(data.tochigi.counts[0],0);
 assert.match(maintenanceSection('上期','',[record(1400),record(1400),record(1400)]),/¥1pt/);
});
test('missing months stay blank and do not hide zero activity or double count monthly data',()=>{
 assert.equal(maintenanceMonth({E49:0,E50:0,E16:0,E85:0},'E',null),null);
 assert.equal(combineMaintenance([null,undefined]),null);
 const zero=maintenanceMonth({E53:0,E59:0},'E',null);
 assert.equal(combineMaintenance([null,zero]).months,1);
 assert.match(maintenanceSection('下期','',[zero]),/¥0pt/);
 const confirmed={m:{tochigi:[1000,0,0,0],koga:[1000,0,0,0]},counts:{tochigi:[1,0,0,0],koga:[2,0,0,0]}};
 const annual=maintenanceMonth({E53:4200,E59:4200,E85:0},'E',confirmed);
 assert.equal(combineMaintenance([annual]).total,8400);
 assert.equal(annual.tochigi.counts[0],0);
 assert.equal(annual.koga.counts[0],2);
});
test('older monthly reports have phone through NHK in J to O and no total row',()=>{
 const map={J57:'電話',B59:'浅野',B60:'小林',B61:'西沢',B62:'遠藤',J59:2,J60:5,O62:1};
 const data=readOpDetails(map,name=>name);
 assert.deepEqual(data.total,[7,0,0,0,0,1]);
});
