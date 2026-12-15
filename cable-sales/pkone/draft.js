import {column} from './inbox.js';

const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const normalize=value=>String(value??'').normalize('NFKC').replace(/\s+/g,'');

export function validateTemplate(book){
 const sheet=book.sheets['栃木PK'];
 if(!sheet||!book.sheets['実績']||!book.sheets['栃木キャン'])throw Error('ひな形には「実績」「栃木PK」「栃木キャン」が必要です。');
 for(const [ref,label] of Object.entries({B3:'契約日',E3:'担当',F3:'名前',K3:'TV',Z3:'NET',AP3:'電話',AT3:'NHK',BK3:'戸建真水合計',BL3:'マンション真水合計'})){
  if(!normalize(sheet.map[ref]).startsWith(label))throw Error('ひな形の栃木PK '+ref+' が「'+label+'」と異なります。');
 }
 for(let i=6;i<=137;i++)for(let j=1;j<=65;j++){
  if([62,63].includes(j))continue;
  const ref=column(j)+i;
  if(normalize(sheet.map[ref]))throw Error('栃木PKの'+ref+'に入力があります。明細が空のひな形を選んでください。');
 }
}

// Only populate a copy of the empty input area. Never use a confirmed file as a blank.
export async function buildDraft(book,sales){
 validateTemplate(book);
 if(!sales.records.length||sales.records.length>132)throw Error('栃木PKの転記範囲は6〜137行です。契約件数を確認してください。');
 const {doc}=book.sheets['栃木PK'];
 const cells=new Map(Array.from(doc.getElementsByTagNameNS(ns,'c'),c=>[c.getAttribute('r'),c]));
 const rows=new Map(Array.from(doc.getElementsByTagNameNS(ns,'row'),r=>[Number(r.getAttribute('r')),r]));
 const element=(tag,text)=>{
  const node=doc.createElementNS(ns,tag);
  if(text!=null)node.textContent=String(text);
  return node;
 };
 function cellAt(col,i){
  const ref=col+i;
  if(cells.has(ref))return cells.get(ref);
  const row=rows.get(i);
  if(!row)throw Error('栃木PK '+i+'行目の書式を確認してください。');
  const node=element('c');
  node.setAttribute('r',ref);
  const style=cells.get(col+'6')?.getAttribute('s');
  if(style)node.setAttribute('s',style);
  const order=c=>c.length*10000+c.charCodeAt(0)*100+(c.charCodeAt(1)||0);
  const next=[...row.children].find(c=>order(c.getAttribute('r').replace(/\d/g,''))>order(col));
  row.insertBefore(node,next||null);
  cells.set(ref,node);
  return node;
 }
 sales.records.forEach((record,index)=>{
  const i=index+6;
  for(const [col,value] of Object.entries(record)){
   const cell=cellAt(col,i);
   if(cell.getElementsByTagNameNS(ns,'f').length)throw Error('栃木PK '+col+i+'の数式は上書きできません。');
   cell.replaceChildren();
   if(typeof value==='number'&&Number.isFinite(value)){
    cell.removeAttribute('t');cell.append(element('v',value));
   }else{
    // Keep names, leading phone zeroes and literal text (including "=") as strings.
    cell.setAttribute('t','inlineStr');
    const inline=element('is'),text=element('t',value);
    text.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
    inline.append(text);cell.append(inline);
   }
  }
  for(const [col,formula] of Object.entries({
   BK:'SUM(K@:P@,Z@,AB@:AD@,AE@:AF@,AH@)',
   BL:'SUM(Q@:S@,AI@)',
   BO:'SUM(K@:P@)+SUM(Z@:AH@)+SUM(Q@:S@)*0.8+AI@*0.75'
  })){
   const cell=cellAt(col,i);
   if(cell.getElementsByTagNameNS(ns,'f').length)continue;
   if(normalize(cell.textContent))throw Error('栃木PK '+col+i+'の入力値を確認してください。');
   cell.removeAttribute('t');cell.replaceChildren(element('f',formula.replaceAll('@',i)));
  }
 });
 // Discard stale caches for all formulas that depend on the new detail rows.
 for(const name of ['栃木PK','実績']){
  const sh=book.sheets[name];
  for(const formula of sh.doc.getElementsByTagNameNS(ns,'f')){
   formula.parentElement.getElementsByTagNameNS(ns,'v')[0]?.remove();
  }
  book.zip.file(sh.path,new XMLSerializer().serializeToString(sh.doc));
 }
 const calc=book.book.getElementsByTagNameNS(ns,'calcPr')[0];
 if(!calc)throw Error('ひな形にExcelの計算設定がありません。Excelで保存し直してください。');
 calc.setAttribute('calcMode','auto');calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');
 book.zip.file('xl/workbook.xml',new XMLSerializer().serializeToString(book.book));
 return book.zip.generateAsync({type:'blob',compression:'DEFLATE',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
