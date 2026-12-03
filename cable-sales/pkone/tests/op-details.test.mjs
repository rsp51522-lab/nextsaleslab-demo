import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readOpDetails,opDetailsRows,readAnnualOpDetails,resolveOpDetails} from '../op-details.js';
const columns=['N','O','P','Q','R','S'];
const names=['浅野','小林','西沢','遠藤'];
const normalize=value=>names.find(name=>String(value).replace(/\s/g,'').startsWith(name))||String(value||'');
function fixture(){
 const map={};
 const counts=[[39,7,3,1,3,6],[8,1,0,1,0,1],[14,1,0,0,1,2],[2,1,3,0,1,0],[15,4,0,0,1,3]];
 counts.forEach((values,i)=>columns.forEach((col,j)=>map[`${col}${58+i}`]=String(values[j])));
 names.forEach((name,i)=>map[`B${59+i}`]=name);
 return map;
}
test('all six OP columns and source total match the requested workbook range',()=>{
 const data=readOpDetails(fixture(),normalize);
 assert.deepEqual(data.total,[39,7,3,1,3,6]);
 assert.deepEqual(data.rows.浅野,[8,1,0,1,0,1]);assert.deepEqual(data.rows.小林,[14,1,0,0,1,2]);
 assert.deepEqual(data.rows.西沢,[2,1,3,0,1,0]);assert.deepEqual(data.rows.遠藤,[15,4,0,0,1,3]);
});
test('name labels keep counts with their owner when rows move',()=>{
 const map=fixture();map.B59='小林コバヤシ ';map.B60='浅野';
 const data=readOpDetails(map,normalize);assert.deepEqual(data.rows.小林,[8,1,0,1,0,1]);assert.deepEqual(data.rows.浅野,[14,1,0,0,1,2]);
});
test('blank counts are zero; invalid cells are flagged without hiding valid counts',()=>{
 const map=fixture();delete map.N59;map.O59='';map.P59='#REF!';map.Q59='abc';map.R59='-1';map.S59='1.5';
 const data=readOpDetails(map,normalize);assert.deepEqual(data.rows.浅野,[0,0,null,null,null,null]);
 assert.match(opDetailsRows(data),/要確認/);assert.deepEqual(data.rows.小林,[14,1,0,0,1,2]);
});
test('total remains the source value even if the individual sum differs',()=>{
 const map=fixture();map.N58='100';assert.equal(readOpDetails(map,normalize).total[0],100);
});
test('missing imports and missing employees show an explicit status',()=>{
 assert.equal((opDetailsRows(null).match(/未取込/g)||[]).length,30);
 const map=fixture();map.B59='別担当';assert.equal((opDetailsRows(readOpDetails(map,normalize)).match(/未取込/g)||[]).length,6);
});

function annualFixture(){
 const map={};
 for(const [item,start] of [43,47,51,55,59,63].entries())names.forEach((name,i)=>{map[`C${start+i}`]=name;map[`I${start+i}`]=String(fixture()[`${columns[item]}${59+i}`]);});
 return map;
}
test('annual November entries supply all six items even when monthly caches are old zeroes',()=>{
 const monthly=fixture();for(let row=58;row<=62;row++)for(const col of columns)monthly[`${col}${row}`]='0';
 const data=resolveOpDetails(readAnnualOpDetails(annualFixture(),11,normalize),readOpDetails(monthly,normalize));
 assert.equal(data.source,'annual');assert.deepEqual(data.total,[39,7,3,1,3,6]);
 for(const name of names)assert.deepEqual(data.rows[name],readOpDetails(fixture(),normalize).rows[name]);
});
test('annual-only imports show OP counts without the sales or monthly workbook',()=>{
 const data=resolveOpDetails(readAnnualOpDetails(annualFixture(),11,normalize),null);
 assert.deepEqual(data.rows.浅野,[8,1,0,1,0,1]);assert.deepEqual(data.total,[39,7,3,1,3,6]);
});
test('fallback is per person and per item; explicit annual zeroes retain priority',()=>{
 const map=annualFixture();delete map.I43;map.I47=0;
 const monthly=fixture();monthly.O59=99;
 const data=resolveOpDetails(readAnnualOpDetails(map,11,normalize),readOpDetails(monthly,normalize));
 assert.equal(data.source,'mixed');assert.equal(data.rows.浅野[0],8);assert.equal(data.rows.浅野[1],0);
 assert.deepEqual(data.total,[39,6,3,1,3,6]);
});
test('unknown and invalid annual entries remain visible without invented zeroes',()=>{
 const map=annualFixture();delete map.I43;map.I47='#REF!';
 const data=resolveOpDetails(readAnnualOpDetails(map,11,normalize),null);
 assert.equal(data.rows.浅野[0],undefined);assert.equal(data.total[0],undefined);assert.equal(data.total[1],null);
 assert.match(opDetailsRows(data),/未取込/);assert.match(opDetailsRows(data),/要確認/);
});
test('annual rows follow labels and periods, including the June-to-May year boundary',()=>{
 const map=annualFixture();map.C43='小林コバヤシ ';map.C44='浅野';map.D43=25;map.O43=30;
 assert.equal(readAnnualOpDetails(map,11,normalize).rows.小林[0],8);
 assert.equal(readAnnualOpDetails(map,6,normalize).rows.小林[0],25);
 assert.equal(readAnnualOpDetails(map,5,normalize).rows.小林[0],30);
 assert.equal(readAnnualOpDetails(map,12,normalize),null);
 assert.equal(readAnnualOpDetails(map,13,normalize),null);
});
test('blank annual OP months fall back to the selected monthly source and its source total',()=>{
 const monthly=readOpDetails(fixture(),normalize);monthly.total[0]=100;
 assert.deepEqual(resolveOpDetails(readAnnualOpDetails({},11,normalize),monthly).total,[100,7,3,1,3,6]);
 assert.equal(resolveOpDetails(null,null),null);
});
