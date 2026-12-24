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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';
const { createXlsxDocumentSession } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');

const [folder,mode='check']=process.argv.slice(2);
const load=name=>readFileSync(join(folder,name));
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const tests=new Map(load('回归索引.tsv').toString().trim().split(/\r?\n/u).slice(1).map(line=>{
  const [source,,count,status]=line.split('\t');
  assert.equal(status,'通过');
  return [source.replace('scripts/check-xlsx-','').replace('.mjs',''),Number(count)];
}));
const start='External-本机回归原件.xlsx',middle='Mokrew-本机回归补录.xlsx',end='External-本机回归复核.xlsx';
const sheetId='workbook:sheet:1';
const open=path=>createXlsxDocumentSession(path,load(path));
function observe(book,last,reviewed=false){
  const read=cell=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',cell,sheetId}}).xlsx.cell.value;
  const rows=[];
  for(let i=2;i<=last;i++){
    const key=read('D'+i);
    assert.ok(tests.has(key),key);
    assert.equal(read('B'+i),tests.get(key));
    assert.equal(read('C'+i),0);
    rows.push([key,read('B'+i),read('C'+i)]);
  }
  const total=rows.reduce((n,row)=>n+row[1],0);
  assert.equal(read('B11'),total);
  assert.equal(read('C11'),0);
  const formulas=book.ast().worksheets.get(sheetId).cells.filter(c=>c.formula).map(c=>c.formula.text);
  assert.deepEqual(formulas,['SUM(B2:B10)','SUM(C2:C10)']);
  if(reviewed)assert.equal(read('A13'),'External 本机重开');
  return {rows,total,formulas,parts:[...book.entries().keys()].sort()};
}
const book=open(start),original=observe(book,9);
const commands=['标量函数',tests.get('scalar-functions'),0,'scalar-functions'].map((value,i)=>({
  kind:'sheet.setCell',sheet:sheetId,cell:'ABCD'[i]+'10',value,
}));
book.apply({kind:'document.batch',commands});
const appended=observe(book,10);
assert.equal(appended.total,93);
const bytes=book.serialize();
assert.deepEqual(observe(createXlsxDocumentSession(middle,bytes),10),appended);
book.undo();assert.equal(observe(book,9).total,54);
book.redo();assert.equal(observe(book,10).total,93);
if(mode==='prepare'){
  for(const name of [middle,end])writeFileSync(join(folder,name),bytes,{flag:'wx'});
  console.log(original.total,appended.total);
}else{
  assert.deepEqual(observe(open(middle),10),appended);
  const returned=open(end),saved=observe(returned,10,true);
  assert.deepEqual(saved.rows,appended.rows);
  const report={original,appended,saved,sha256:Object.fromEntries([start,middle,end].map(n=>[n,digest(load(n))]))};
  writeFileSync(join(folder,'反向往返.json'),JSON.stringify(report,null,2)+'\n');
  console.log('External, edited, returned',original.total,appended.total,saved.total);
}
