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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { installed } from '../document-check.mjs';
import { blank, open, sheet, set, formula, batch, read, sha } from '../xlsx-function-roundtrip.mjs';
import { cases } from '../xlsx-exchange/operand-cases.mjs';

const { xlsxStoredFormulaText } = await installed('document/dist/xlsx/formula-language.js');
const name='operands.xlsx',options={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const guard=expr=>'IF($A$1=1,'+expr+',-987654321)';
// The editor qualifies newly authored extension functions at entry.
// Test the exact persisted text, including the namespace, after every hop.
const localExpressions = new Map([
  ['LET(t,4,t*3)','_xlfn.LET(_xlpm.t,4,_xlpm.t*3)'],
  ['LET(t,5,t*3)','_xlfn.LET(_xlpm.t,5,_xlpm.t*3)'],
  ['LET(t,5,t+3)','_xlfn.LET(_xlpm.t,5,_xlpm.t+3)'],
]);
const stored = expr => guard(localExpressions.get(expr) ?? (/^(ROUNDBANK|SUBSTITUTES)\(/u.test(expr)
  ? xlsxStoredFormulaText(expr)
  : expr.replace(/^(NUMBERVALUE|PDURATION|PERCENTOF|TEXTAFTER|TEXTBEFORE|UNICHAR|UNICODE|VALUETOTEXT)\(/u,'_xlfn.$1(')));
const calls=(stage,column='P')=>cases.map(c=>formula(column+c.cell.slice(1),guard(c.expressions[stage])));
const columns=['P','R','S','T'];
const error=v=>['#NUM!', '#VALUE!', '#N/A'].includes(v);
const kind=v=>typeof v==='string'?(error(v)?'error':'formulaString'):typeof v;
const tolerance=5e-13;
function matches(v,expected,id){
  if(typeof v!=='number'||typeof expected!=='number'||(Number.isInteger(expected)&&!['F085','F102','F342'].includes(id)))return v===expected;
  return Math.abs(v-expected)<=tolerance*Math.max(1,Math.abs(expected));
}

// These counters let the operator see a complete column comparison on
// reopening a document, without recalculating it in an external editor.
const counters=['R','S','T'].map(col=>{
  const terms=cases.map(({cell,values})=>{
    const other=col+cell.slice(1);
    const eq='IF('+cell+'='+other+',1,0)';
    return values.some(error)?'IFERROR('+eq+',IF(AND(ISERROR('+cell+'),ISERROR('+other+')),1,0))':eq;
  });
  return 'SUM('+terms.join(',')+')';
});
export function prepare(){
  const s=blank(name,options);
  batch(s,set('A1',0),formula('B1','A1*100+17'),...counters.map((f,i)=>formula('CDE'[i]+'1',f)),
    ...calls(0),...calls(1,'R'),...calls(2,'S'),...calls(0,'T'));
  return s;
}
export const reopen=bytes=>open(name,bytes,options);
export function inspect(s,stage,on=1){
  assert.equal(s.ast().worksheets.size,1);
  const cells=s.ast().worksheets.get(sheet).cells;
  assert.equal(cells.length,cases.length*4+5);
  const controls=[...'ABCDE'].map(c=>read(s,c+'1'));
  assert.equal(controls[0].value,on);
  assert.equal(controls[1].value,on*100+17);
  assert.equal(controls[1].formula.text,'A1*100+17');
  const failures=[],records={};
  for(const c of cases){
    const row=records[c.id]={};
    for(const [j,index] of [stage,1,2,0].entries()){
      const address=columns[j]+c.cell.slice(1);
      const x=read(s,address);
      const {value:v,valueKind:t,formula:f,resultSource:src}=x;
      const expected=on?c.values[index]:-987654321;
      const issue=[];
      if(!matches(v,expected,c.id)||t!==kind(expected))issue.push('result');
      if(f?.text!==stored(c.expressions[index]))issue.push('formula');
      if(issue.length)failures.push({id:c.id,address,issue,v,t,expected,formula:f?.text});
      row[columns[j]]={v,t,f:f?.text,src};
    }
  }
  return {stage,on,controls:controls.map(x=>x.value),failures,records};
}
function check(s,stage,on=1){
  const r=inspect(s,stage,on);
  assert.deepEqual(r.failures,[]);
  assert.equal(r.controls[stage===0?4:stage+1],cases.length);
  return r;
}
export function edit(s,stage,observe=check){
  const records=[];
  const verify=(i,on=1)=>records.push(observe(s,i,on));
  verify(stage%3,stage===0?0:1);
  s.apply({kind:'workbook.recalculate'});
  verify(stage%3,stage===0?0:1);
  if(stage===0){s.apply(set('A1',1));verify(0);}
  const target=stage===3?1:(stage+1)%3;
  batch(s,...calls(target));
  verify(target);
  s.undo();verify(stage%3);
  if(stage!==3){
    s.redo();verify(target);
    if(stage===2){
      s.apply(set('A1',0));verify(0,0);
      s.apply(set('A1',1));verify(0);
    }
  }
  return records;
}
export function publish(s,stage,on=1,observe=check){
  const outputs=new Map(),hashes={};
  for(const mode of ['incremental','full']){
    const {bytes}=s.compile({mode});
    const hash=sha(bytes);
    hashes[mode]=hash;
    const t=reopen(bytes);
    try{
      const result=observe(t,stage,on);
      if(!outputs.has(hash))outputs.set(hash,{bytes,result});
    }finally{t.close();}
  }
  observe(s,stage,on);
  return {hashes,outputs};
}
if(import.meta.main){
  test('235 scalar formulas survive recalculation, undo, incremental and full saves',()=>{
    assert.equal(new Set(cases.map(c=>c.cell)).size,cases.length);
    let s=prepare();
    try{
      let outputs=publish(s,0,0).outputs;
      for(let stage=0;stage<=3;stage++){
        s.close();
        s=reopen(outputs.values().next().value.bytes);
        edit(s,stage);
        if(stage<3)outputs=publish(s,(stage+1)%3).outputs;
      }
    }finally{s.close();}
  });
}
