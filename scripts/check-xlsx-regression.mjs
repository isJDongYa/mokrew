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
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
const { createXlsxDocumentSession: open,createEmptyXlsxDocumentSession: blank } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { xlsxFunctionInventory: inventory } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js');
import {additions,checkMatrix,checkTrace,localFunctions,modes,sha} from './xlsx-regression-contract.mjs';

const sheet='workbook:sheet:1';
const formula=(cell,text)=>({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text}});
const read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
test('X14 value, display-independent AST and both compilers preserve cancellation residuals',()=>{
  const book=blank('precision.xlsx',{preview:false});
  try{
    book.apply({kind:'document.batch',commands:[
      {kind:'sheet.setRange',sheet,startCell:'H3',values:[[1e16],[1],[-1e16]]},
      formula('J29','SUM(H3:H5)'),formula('J30','AVERAGE(H3:H5)'),formula('J31','SUM(1E16,1,-1E16)')]});
    const check=s=>assert.deepEqual(['J29','J30','J31'].map(c=>read(s,c).value),[1,1/3,1]);
    check(book);
    for(const mode of ['incremental','full']){
      const saved=open('precision.xlsx',book.compile({mode}).bytes,{preview:false});
      try{check(saved);saved.apply({kind:'workbook.recalculate'});check(saved);}finally{saved.close();}
    }
  }finally{book.close();}
});
test('K-061 ETS arities match callable min and max, and reject each adjacent invalid arity',()=>{
  const book=blank();
  try{
    const vals='{2;4;6;8;10;12;14;16}',time='{1;2;3;4;5;6;7;8}';
    for(const [name,min,args] of [
      ['FORECAST.ETS',3,['9',vals,time,'0','1','1']],
      ['FORECAST.ETS.CONFINT',3,['9',vals,time,'0.95','0','1','1']],
      ['FORECAST.ETS.SEASONALITY',2,[vals,time,'1','1']],
      ['FORECAST.ETS.STAT',3,[vals,time,'8','0','1','1']],
    ]){
      const item=inventory.find(x=>x.name===name);
      assert.deepEqual([item.minimumArguments,item.maximumArguments],[min,args.length],name);
      const forms=[args.slice(0,min-1),args.slice(0,min),args,[...args,'1']];
      book.apply({kind:'document.batch',commands:forms.map((a,i)=>formula('A'+(i+1),name+'('+a.join(',')+')'))});
      for(const n of [1,4])assert.equal(read(book,'A'+n).value,'#VALUE!',name+' invalid '+n);
      for(const n of [2,3])assert.ok(Number.isFinite(read(book,'A'+n).value),name+' valid '+n);
    }
  }finally{book.close();}
});
test('profile changes, lost functions and forbidden operations block acceptance',()=>{
  const local=localFunctions(inventory);
  for(const name of ['SUM',...additions.keys()]){
    assert.throws(()=>localFunctions(inventory.filter(i=>i.name!==name)),assert.AssertionError);
  }
  assert.throws(()=>localFunctions([...inventory,{name:'NO_VECTOR',support:'recalculate'}]),assert.AssertionError);
  assert.throws(()=>localFunctions([...inventory,local[0]]),assert.AssertionError);
  const trace=inventory.filter(x=>x.observedResult&&!x.introduced).map(x=>['suite',x.name,'function','number','1','1']);
  checkTrace(trace,inventory,true);
  for(const outcome of ['forbidden','bytes'])assert.throws(()=>checkTrace([...trace,['suite','edit','visit',outcome,'1','1']],inventory,false));
  assert.throws(()=>checkTrace(trace.slice(1),inventory,false));
  assert.throws(()=>checkTrace([...trace,['suite','UNKNOWN','function','number','1','1']],inventory,false));
});
if(process.argv[2]){
  test('seven-mode coverage rejects missing, repeated, stale, forged and mistyped rows',()=>{
    const folder=process.argv[2];
    const data=readFileSync(folder+'/参数矩阵.json');
    const info=JSON.parse(readFileSync(folder+'/回归版本.json'));
    const local=localFunctions(inventory);
    assert.equal(info.catalog,sha(JSON.stringify(inventory)));
    assert.equal(info.matrix,sha(data));
    assert.equal(info.rows,local.length*modes.length);
    const rows=JSON.parse(data);
    checkMatrix(rows,local);
    const invalid=group=>assert.throws(()=>checkMatrix(group,local),assert.AssertionError);
    const qualified=rows.find(r=>r.name==='LET' && r.mode==='原始');
    assert.ok(qualified.canonical.includes('_xlpm.t'));
    const missing=qualified.canonical.replace('_xlpm.t','t');
    invalid(rows.map(r=>r===qualified?{...r,canonical:missing,saved:missing}:r));
    invalid(rows.slice(1));
    invalid([...rows.slice(1),rows[1]]);
    for(const change of [{mode:'other'},{evaluation:null},{expression:'SUM(1)'},{saved:null},{reopened:'changed'}])
      invalid([{...rows[0],...change},...rows.slice(1)]);
    for(const name of additions.keys()){
      invalid(rows.map(row=>row.name===name&&row.mode==='原始'?{...row,value:0,reopened:0}:row));
    }
  });
}

if(process.argv[3]){
  test('private transaction probes cover the expected non-error calls and no forbidden operations',()=>{
    const trace=readFileSync(process.argv[3],'utf8').trimEnd().split(/\r?\n/u).map(row=>row.split('\t'));
    checkTrace(trace,inventory,false);
  });
}
