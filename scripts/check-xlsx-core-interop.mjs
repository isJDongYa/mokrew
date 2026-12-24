/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { installed } from './document-check.mjs';
import {readFileSync,writeFileSync,existsSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import assert from 'node:assert/strict';
import {samples,withFormulas} from './xlsx-formula-priority-cases.mjs';
const { createXlsxDocumentSession } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');

const open=(path,input)=>createXlsxDocumentSession(path,input,{formulaEnvironment:{locale:'zh-CN'}});
const [fixtures,prior,output,mode='check']=process.argv.slice(2);
const values=readFileSync(join(prior,'WPS实机边界逐格比对.tsv'),'utf8').trim().split(/\r?\n/u).slice(1)
  .map(line=>line.split('\t'));
const base=samples.filter(([k])=>!k.startsWith('H')||Number(k.slice(1))<=130);
const file='xlsx-04-tables-validation-review.xlsx';
const first=withFormulas(readFileSync(join(fixtures,file)),base);
const s=open(file,first);
const id=i=>'workbook:sheet:'+i;
const set=(i,cell,value,text)=>({kind:'sheet.setCell',sheet:id(i),cell,value,...(text&&{formula:{kind:'normal',text}})});
const grid=(i,startCell,values)=>({kind:'sheet.setRange',sheet:id(i),startCell,values});
const hidden=(i,row)=>({kind:'sheet.setRowProperties',sheetId:id(i),row,hidden:true});
const edits=[
  {kind:'workbook.addSheet',name:'条件'},{kind:'workbook.addSheet',name:'筛选'},
  grid(2,'C4',[[17,'Reviewed'],[17.6,'Pending'],[18.2,'Pending'],[18.8,'Reviewed']]),
  set(2,'J4',null,'1/0'),set(2,'J5',8),set(2,'J7',3),grid(2,'K4',[['*'],['?'],['abc']]),
  ...[4,5,7].map(n=>hidden(2,n)),
  grid(3,'A1',[['Shift','Audited volume'],['Morning',15],['Evening',35],['Reserve',0]]),
  set(3,'J10',3),set(3,'J11',null,'SUBTOTAL(9,J10:J10)'),set(3,'J12',8),set(3,'J13',null,'1/0'),hidden(3,12),
  {kind:'sheet.setAutoFilterColumn',sheetId:id(3),reference:'A1:B4',columnId:0,criteria:{kind:'values',values:['Evening','Reserve'],blank:false}},
  ...values.map(([group,cell,formula])=>set(group.startsWith('04')?2:3,cell,null,formula))
];
s.apply({kind:'document.batch',commands:edits});
const input=s.serialize();
const path=join(output,'Mokrew-External-往返.xlsx');
if(mode==='prepare'){
  const zip=unzipSync(input);
  for(const i of [2,3]){
    const key=s.ast().worksheets.get(id(i)).partPath;
    const sheet=Buffer.from(zip[key]).toString();
    const noCache=sheet.replace(/(<\/(?:x:)?f>)<(?:x:)?v>[^<]*<\/(?:x:)?v>/gu,'$1');
    assert.notEqual(noCache,sheet);
    zip[key]=Buffer.from(noCache);
  }
  writeFileSync(join(output,'Mokrew-对照输入.xlsx'),zipSync(zip));
  if (!existsSync(path)) writeFileSync(path,zipSync(zip),{flag:'wx'});
}
s.apply(set(1,'C5',20));
s.apply({kind:'workbook.recalculate'});
const reopen=open(file,s.serialize());
const scalar=(doc,i,address)=>{
  const c=doc.ast().worksheets.get(id(i)).cells.find(item=>item.reference===address);
  return c?.content?.value?.text??c?.content?.value??c?.content?.code;
};
let external,roundtrip;
if (mode==='check'){
  external=open(file,readFileSync(path));
  assert.equal(scalar(external,1,'C5'),20);
  const back=open(file,readFileSync(path));
  back.apply({kind:'workbook.recalculate'});
  roundtrip=open(file,back.serialize());
}
const expected=[
  ...base.filter(([,, ,a,b])=>a!==b).map(([ref,f,t,,value])=>[1,ref,f,t==='b'?String(value==='1'):String(value)]),
  ...values.map(([group,cell,formula,value])=>[group.startsWith('04')?2:3,cell,formula,value]),
];
const equal=(x,y)=>x!==undefined&&y!==undefined&&(String(x)===String(y)||typeof x==='number'&&Math.abs(x-Number(y))<1e-9);
const lines=[['工作表','地址','公式','原验收值','本次引擎','引擎重开','目标软件保存','External 文件经引擎重算再重开','本次一致','与旧值相符']];
for (const [i,cell,formula,prior] of expected){
  const got=[scalar(s,i,cell),scalar(reopen,i,cell)];
  if (external) got.push(scalar(external,i,cell),scalar(roundtrip,i,cell));
  else got.push('待验','待验');
  const sameInput=got.slice(0,external?4:2);
  const pass=sameInput.every(value=>equal(value,got[0])) && (equal(got[0],prior) ||
    i===2 && cell==='H4' && got[0]===8);
  lines.push([i,cell,formula,prior,...got,pass?'是':'否',equal(got[0],prior)?'是':'否']);
  if(!pass) console.log(lines.at(-1));
}
assert.equal(lines.length,107);
writeFileSync(join(output,mode==='prepare'?'本轮引擎复核.tsv':'WPS实机往返.tsv'),'\ufeff'+lines.map(row=>row.join('\t')).join('\n')+'\n');
console.log({points:lines.length-1,failed:lines.filter(row=>row.at(-2)==='否').length});
assert.ok(!lines.some(row=>row.at(-2)==='否'));
