import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import vm from 'node:vm';
import {readOpDetails} from '../op-details.js';
const source=await readFile(new URL('../app-20260930-1825.js',import.meta.url),'utf8');
const functions=source.slice(source.indexOf('function annualRepCounts('),source.indexOf('function sizeViewSummary('));
const update=source.slice(source.indexOf('function updateAnnualRepCounts('),source.indexOf('async function updateAnnual('));
const names=['浅野','小林','西沢','遠藤'];
function fixture(){
 const map={};for(let i=0;i<4;i++)for(const r of [9,13,21])map[`C${r+i}`]=names[i];
 // Synthetic values, unrelated to production employee results.
 for(let i=0;i<4;i++){map[`I${9+i}`]=10+i;map[`I${13+i}`]=11+i;map[`I${21+i}`]=1;}
 return {sheets:{営業:{map}}};
}
const context=vm.createContext({Number,Object,String,Error,monthCol:(n,base)=>String.fromCharCode(base+[6,7,8,9,10,11,12,1,2,3,4,5].indexOf(n)),repName:name=>names.find(n=>String(name).replace(/\s+/g,'').startsWith(n))||String(name||''),setCell:()=>{throw Error('Annual entries must remain unchanged');}});
vm.runInContext(`${functions}\n${update}\nthis.read=annualRepCounts;this.total=repTotal;this.update=updateAnnualRepCounts;`,context);
test('annual individual rows are read from the selected fiscal-month column',()=>{
 const data=context.read(fixture(),11);assert.equal(data.rows.浅野.result,10);assert.equal(data.rows.遠藤.fresh,14);assert.equal(context.total(data,'result'),46);assert.equal(data.warnings.length,0);
 assert.equal(context.read(fixture(),12),null);
});
test('blank cancellation cells display zero for an entered person',()=>{
 const book=fixture();delete book.sheets.営業.map.I21;book.sheets.営業.map.I13=10;
 const data=context.read(book,11);assert.equal(data.rows.浅野.cancel,0);assert.equal(data.warnings.length,0);
});
test('inconsistent entered values remain visible with a warning',()=>{
 const book=fixture();book.sheets.営業.map.I9=100;
 const data=context.read(book,11);assert.equal(data.rows.浅野.result,100);assert.equal(data.rows.小林.result,11);assert.ok(data.warnings.some(x=>x.includes('浅野')));
});
test('missing or invalid values do not become invented zeroes',()=>{
 const book=fixture();delete book.sheets.営業.map.I10;book.sheets.営業.map.I15='#REF!';
 const data=context.read(book,11);assert.equal(data.rows.小林.result,null);assert.equal(data.rows.西沢.fresh,null);assert.equal(context.total(data,'result'),null);assert.equal(data.rows.遠藤.result,13);
});
test('future-month cached zero results are not treated as entered personal figures',()=>{
 const book=fixture();for(let r=9;r<=12;r++)book.sheets.営業.map[`J${r}`]=0;
 assert.equal(context.read(book,12),null);
});
test('a zero-activity month explicitly filled with zeroes is still an entered month',()=>{
 const book=fixture();for(let r=9;r<=24;r++)book.sheets.営業.map[`J${r}`]=0;
 assert.equal(context.total(context.read(book,12),'result'),0);
});
test('monthly imports never overwrite existing annual individual entries',()=>{
 const book=fixture(),before=JSON.stringify(book);
 context.update(book,{repCountsError:'',repCounts:Object.fromEntries(names.map(n=>[n,{result:999,fresh:999,cancel:0}]))},11);
 assert.equal(JSON.stringify(book),before);
});
test('annual labels map reordered employees to their own figures',()=>{
 const book=fixture();for(const start of [9,13,21]){book.sheets.営業.map[`C${start}`]='小林こばやし';book.sheets.営業.map[`C${start+1}`]='浅野あさの';}
 const data=context.read(book,11);assert.equal(data.rows.小林.result,10);assert.equal(data.rows.浅野.result,11);
});

test('current monthly personal sales use the summary net amount without double cancellation',()=>{
 const data=source.slice(source.indexOf('function confirmedData('),source.indexOf('function setCell('));
 const ctx=vm.createContext({Number,Object,String,Error,readOpDetails,repName:context.repName,value:(map,ref)=>Number(map?.[ref])||0});
 vm.runInContext(data+';this.read=confirmedData;',ctx);
 const s={B59:'浅野',C59:240,D59:300,F59:60,B60:'小林',C60:0,D60:0,F60:0};
 const d=ctx.read({sheets:{実績:{map:s},栃木キャン:{map:{}},栃木PK:{map:{C180:'合計',J180:99999}}}});
 assert.equal(d.repNetSales.浅野,240);assert.equal(d.repSales.浅野,300);assert.equal(d.repNetSales.小林,0);assert.equal(d.repSales.合計,undefined);
});
