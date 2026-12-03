const columns=['N','O','P','Q','R','S'];
const names=['浅野','小林','西沢','遠藤'];
export function readOpDetails(map,normalizeName){
 const counts=row=>columns.map(col=>{
  const raw=map[`${col}${row}`];
  if(raw===undefined||raw===null||String(raw).trim()==='')return 0;
  const number=Number(raw);
  return Number.isFinite(number)&&number>=0&&Number.isInteger(number)?number:null;
 });
 const rows={};
 for(let row=59;row<=62;row++){
  const name=normalizeName(map[`B${row}`]);
  if(names.includes(name))rows[name]=counts(row);
 }
 return {rows,total:counts(58)};
}
export function opDetailsRows(data){
 const cells=values=>columns.map((_,i)=>`<td>${values===undefined?'未取込':values[i]===null?'要確認':values[i]}</td>`).join('');
 return names.map(name=>`<tr><th scope="row">${name}</th>${cells(data?.rows[name])}</tr>`).join('')+`<tr class="op-total"><th scope="row">合計</th>${cells(data?.total)}</tr>`;
}
