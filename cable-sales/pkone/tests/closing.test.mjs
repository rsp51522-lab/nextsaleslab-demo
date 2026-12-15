import {test} from 'node:test';
import assert from 'node:assert/strict';
import {snapshot} from '../inbox.js';
import {calculation,localRates,checkPrices} from '../sales-calc.js';

const bill=(records,cancelRecords=[],fields={})=>({records,cancelRecords,...fields});
const rates=[{col:'AR',price:10},{col:'AS',price:20},{col:'AU',price:30},{col:'AV',price:40},
 {col:'Z',price:11,name:'10ギガ'},{col:'AB',price:11,name:'1ギガ'},{col:'AE',price:21,name:'3ギガ'},
 {col:'AD',price:22,name:'10ギガ'},{col:'AF',price:22,name:'1ギガ'}];
test('telephone, mobile, NHK and cancel charges are calculated once',()=>{
 const {summary:s}=calculation(bill([{AP:1,AQ:2,AS:3,AT:4,Z:2,AD:1}],[{AQ:1,X:1}]),rates);
 assert.deepEqual(s.byGroup.op,{count:10,yen:300});
 assert.equal(s.byGroup.shared.yen,22);
 assert.equal(s.byGroup.existing.yen,22);
 assert.equal(s.cancel,31);
 assert.equal(s.net,313);
});
test('a missing tariff or mismatched network speed never inherits the old template amount',()=>{
 const b=bill([{AE:2,AY:1,Z:1}],[],{network:{AE:'300M',Z:'10/1ギガ'}});
 const {summary:s}=calculation(b,rates);
 assert.equal(s.net,11);
 assert.deepEqual(s.missing.map(x=>x.ref),['栃木PK!AE147','栃木PK!AY147']);
 const changed=rates.map(p=>p.col==='AB'?{...p,price:12}:p);
 assert.equal(calculation(b,changed).summary.net,0);
});
test('a free product is distinct from a missing price on import',()=>{
 const storage={'cable-price-source':JSON.stringify([{index:43,col:'AR',name:'TEL',price:2}]),'cable-price-AR':'0'};
 const prices=localRates({getItem:key=>storage[key]});
 assert.equal(prices[0].price,0);
 const map={AP146:'2'},book={sheets:{実績:{map:{A3:'営業自動計算'}},栃木PK:{map},栃木キャン:{map:{}}}};
 assert.throws(()=>checkPrices(book),/AP147/);
 map.AP147='0';assert.doesNotThrow(()=>checkPrices(book));
});
test('prior AQ and AM layouts align both detail sheets',()=>{
 const cells=new Map([[2,{1:'契約日',4:'担当',5:'名前',10:'TV',25:'NET',42:'電話',46:'NHK',63:'戸建真水合計',64:'マンション真水合計'}],
  [5,{1:46388,4:'A',5:'サンプル',42:1,46:1,63:0}]]);
 const cancellations=new Map([[2,{2:'担当',3:'名前',7:'TV',22:'NET',38:'電話',42:'NHK',57:'戸建真水合計'}],
  [5,{1:46388,2:'A',3:'サンプル',38:1,42:1,57:0}]]);
 const result=snapshot({name:'1月',cells,cancellations},x=>x);
 assert.equal(result.op,2);
 assert.deepEqual(result.cancelRecords,[{C:46388,D:'A',E:'サンプル',AP:1,AT:1}]);
 assert.equal(calculation(result,rates).summary.net,0);
});
test('cancellations retain both NET columns after the spacer and cover the full worksheet range',()=>{
 const {cancel,summary}=calculation(bill([],[{AN:1,AO:2}]),rates);
 assert.equal(Object.keys(cancel.qty).length,54);
 assert.deepEqual(summary.missing.map(x=>x.ref),['栃木キャン!AN40','栃木キャン!AO40']);
 assert.throws(()=>calculation(bill([],[{AK:1}]),rates),/AK/);
});
