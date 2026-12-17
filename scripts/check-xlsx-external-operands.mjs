// Run locally with node --test. The same inputs and checks are used for
// saved files handed off by a real External instance, one revision at a time.
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {createXlsxDocumentSession as open,createEmptyXlsxDocumentSession as blank}
  from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import {cases} from './xlsx-external-operand-cases.mjs';

const sheet='workbook:sheet:1',name='operands.xlsx',options={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const batch=(s,commands)=>s.apply({kind:'document.batch',commands});
const read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
const guard=expr=>'IF($A$1=1,'+expr+',-987654321)';
// The editor qualifies newly authored extension functions at entry.
// Test the exact persisted text, including the namespace, after every hop.
const stored=expr=>guard(expr
  .replace(/^(LET|NUMBERVALUE|PDURATION|PERCENTOF|TEXTAFTER|TEXTBEFORE|UNICHAR|UNICODE|VALUETOTEXT)\(/u,'_xlfn.$1(')
  .replace(/^(ROUNDBANK|SUBSTITUTES)\(/u,'_wpsfn.$1('));
const calls=(stage,column='P')=>cases.map(c=>formula(column+c.cell.slice(1),guard(c.expressions[stage])));
const columns=['P','R','S','T'];
const signature=bytes=>createHash('sha256').update(bytes).digest('hex');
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
  batch(s,[set('A1',0),formula('B1','A1*100+17'),...counters.map((f,i)=>formula('CDE'[i]+'1',f)),
    ...calls(0),...calls(1,'R'),...calls(2,'S'),...calls(0,'T')]);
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
  batch(s,calls(target));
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
    for(const external of [false,true]){
      const settings=external?{mode,target:'compatible-copy',acceptFormulaTextChange:true}:{mode};
      const {bytes,report}=s.compile(settings);
      if(external)assert.equal(report.compatibility.rewritten.length,0);
      const hash=signature(bytes);
      hashes[mode+(external?'-external':'-ordinary')]=hash;
      const t=reopen(bytes);
      try{
        const result=observe(t,stage,on);
        if(!outputs.has(hash))outputs.set(hash,{bytes,result});
      }finally{t.close();}
    }
  }
  observe(s,stage,on);
  return {hashes,outputs};
}
if(import.meta.main){
  test('F-series operands survive recalculation, undo and ordinary / explicit External export',()=>{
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
