import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readOpDetails,opDetailsRows} from '../op-details.js';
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
