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
import { documentCheck, tree as installationRoot } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import {test} from 'node:test';
import { xlsxPart, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'graph-transitions');
// Compare a seeded sequence of workbook edits with cold parses of each physical save.
const { calculateXlsxModel: calculate } = await xlsxPart('spreadsheet/formulaCalculation.js');
const sha=b=>createHash('sha256').update(b).digest('hex');
const name='arch07-X417-73b932fb.xlsx',source=join(checkFiles.fixtures,name);
const input=read(source),build=sha(read(resolve(installationRoot, 'tree-lock.json'))),out=checkFiles.output;

const info=()=>({build,name,original:sha(input)});
const emit=(key,object)=>write(join(out,key+'.json'),JSON.stringify(object,null,2));
const a='workbook:sheet:1',b='workbook:sheet:2';
const set=(cell,value,sheet=a)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const model=(s,opts={})=>{
  const {workbook,worksheets,sharedStrings}=s.ast();
  return calculate(workbook,worksheets,sharedStrings,opts);
};
function semantic(s,graph){
  const cells=[];
  for(const [sheetId,sheet] of s.ast().worksheets)for(const {reference:cell,formula} of sheet.cells){
    const query=scope=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,cell}}).xlsx;
    const {valueKind,value,formulaForms}=query('cell').cell;
    const parents=[...graph.dependencies(sheetId,cell)].sort();
    const children=[...graph.dependents(sheetId,cell)].sort();
    assert.deepEqual(query('dependents').items.map(c=>c.sheetId+'!'+c.cell).sort(),children);
    if(formula){
      const evaluated=graph.value(sheetId,cell);
      assert.equal(evaluated.kind,valueKind);assert.equal(evaluated.value,value);
      assert.equal(typeof formulaForms.effective,'string');
    }
    cells.push({sheetId,cell,valueKind,value,effective:formulaForms?.effective,parents,children});
  }
  return cells.sort((x,y)=>(x.sheetId+x.cell).localeCompare(y.sheetId+y.cell));
}
test('seeded edge edits, sheet renames and inserts match a fresh parse after each command',()=>{
  const seed=0x526da71d;
  let state=seed;
  const pick=n=>{state^=state<<13;state^=state>>>17;state^=state<<5;return (state>>>0)%n};
  const report={...info(),seed,steps:[]};
  let observed=[];
  const s=open(name,input,{preview:false,observeCalculation:e=>observed.push(e)});
  try{
    s.apply({kind:'workbook.addSheet',name:'Rates'});
    s.apply({kind:'document.batch',commands:[set('A1',2,b),set('A2',4,b),set('A3',9,b),
      formula('F1','B1+Rates!A1'),formula('G1','SUM(Rates!A1:A3)+F1'),formula('H1','SUM(C1,F1:G1)')]});
    let plan;
    const captureBindings=next=>{plan=next};
    let previous=semantic(s,model(s,{captureBindings}));
    const check=(kind,command)=>{
      const before=s.state().revision;observed=[];
      assert.ok(s.apply(command).changed);
      assert.equal(s.state().revision,before+1);
      const references=kind==='scalar'?[[a,'A1']]:undefined;
      const calculation=model(s,{bindingPlan:plan,captureBindings,references});
      assert.equal(calculation.metrics.reusedBindings,kind==='scalar');
      const live=semantic(s,calculation);
      const file='step-'+report.steps.length+'.xlsx';
      const path=join(out,file);
      write(path,s.serialize());
      const bytes=read(path);
      const cold=open(name,bytes,{preview:false,calculateOnOpen:false});
      try{
        const fresh=model(cold);
        assert.equal(fresh.metrics.reusedBindings,false);
        assert.deepEqual(semantic(cold,fresh),live,JSON.stringify(command));
        assert.equal(cold.state().dirty,false);
      }finally{cold.close()}
      const transitions=observed.filter(e=>['bound','propagated','complete'].includes(e.stage));
      if(kind==='scalar')assert.ok(transitions.some(e=>e.stage==='bound'));
      assert.ok(s.undo());assert.deepEqual(semantic(s,model(s)),previous);
      assert.ok(s.redo());assert.deepEqual(semantic(s,model(s)),live);
      previous=live;
      report.steps.push({kind,command,before,file,hash:sha(bytes),metrics:calculation.metrics,transitions,live});
    };
    for(let round=0;round<12;round++){
      const kinds=['edge','rename','insert'];
      while(kinds.length){
        const [kind]=kinds.splice(pick(kinds.length),1);
        const sheet=s.ast().workbook.sheets.find(v=>v.id===b).name;
        const rows=s.ast().worksheets.get(b).cells.filter(c=>c.column===1);
        const row=rows[pick(rows.length)].row;
        if(kind==='edge')check(kind,formula('F1',['A1','B1','C1'][pick(3)]+"+'"+sheet+"'!A"+row+'+'+(round+1)));
        else if(kind==='rename')check(kind,{kind:'workbook.renameSheet',sheetId:b,name:'Region '+round+' '+pick(100)});
        else check(kind,{kind:'sheet.insertRows',sheetId:b,beforeRow:row,count:1+pick(2)});
        check('scalar',set('A1',1000+report.steps.length*10+pick(10)));
      }
    }
    assert.equal(sha(read(source)),report.original);
    assert.ok(report.steps.some(t=>t.transitions.some(e=>e.stage==='bound'&&e.parsed===0)));
    emit('mutations',report);
  }catch(e){emit('interrupted',report);throw e}finally{s.close()}
});
test('two orders over a reverse chain and a wide fan converge at the same join',()=>{
  const n=257;
  const commands=[set('A2',10)];
  for(let i=1;i<=n;i++)commands.push(formula('B'+i,(i===n?'A1':'B'+(i+1))+'+1'),formula('C'+i,'A2+'+i));
  commands.push(formula('D1','B1+SUM(C1:C'+n+')'));
  const prepare=open(name,input,{preview:false});
  const file='two-roots.xlsx';
  try{
    assert.ok(prepare.apply({kind:'document.batch',commands}).changed);
    write(join(out,file),prepare.serialize());
  }finally{prepare.close()}
  const bytes=read(join(out,file));
  const cancellation=new AbortController();
  let evaluating=false;
  const completed=[];
  const s=open(name,bytes,{preview:false,calculateOnOpen:false,observeCalculation:e=>{
    if(evaluating&&e.stage==='evaluated'){
      completed.push(e.key);
      if(completed.length===64)cancellation.abort();
    }
  }});
  try{
    const run=references=>{
      const claims=[],returns=[];
      const calculation=model(s,{references,observeCalculation:e=>{
        if(e.stage==='claimed'){
          assert.ok(e.ready,e.key);claims.push(e.key);
        }
        if(e.stage==='evaluated')returns.push(e.key);
      }});
      assert.deepEqual(claims,returns);assert.equal(new Set(returns).size,2*n+1);
      assert.equal(returns.at(-1),a+'!D1');
      const visited=[...returns].sort();
      const values=visited.map(k=>calculation.value(a,k.split('!').at(-1)));
      assert.equal(calculation.value(a,'D1').value,417+n+n*10+n*(n+1)/2);
      return {references,claims,returns,visited,values};
    };
    const first=run([[a,'B257'],[a,'C1'],[a,'A1'],[a,'A2']]),second=run([[a,'C1'],[a,'B257'],[a,'A2'],[a,'A1']]);
    assert.deepEqual(first.visited,second.visited);assert.deepEqual(first.values,second.values);
    const position=first.claims.findIndex((q,i)=>q!==second.claims[i]);
    assert.ok(position!==-1);
    const divergence={position,first:first.claims[position],second:second.claims[position]};
    const old=s.ast(),before=s.state();
    evaluating=true;
    assert.throws(()=>s.apply(set('A2',12),undefined,cancellation.signal),{name:'AbortError'});
    evaluating=false;
    assert.ok(completed.length>=64&&completed.length<n+1);
    assert.equal(s.ast(),old);assert.deepEqual(s.state(),before);assert.equal(sha(s.serialize()),sha(bytes));
    assert.deepEqual(run(first.references),first);
    assert.ok(s.apply(set('A2',12)).changed);
    assert.ok(s.undo());assert.ok(s.redo());
    const revised='retried.xlsx';
    write(join(out,revised),s.serialize());
    const next=open(name,read(join(out,revised)),{preview:false,calculateOnOpen:false});
    try{
      const expected=417+n+n*12+n*(n+1)/2;
      const query=()=>next.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',cell:'D1',sheetId:a}}).xlsx.cell.value;
      assert.equal(query(),expected);
      assert.ok(next.apply(set('A1',418)).changed);assert.equal(query(),expected+1);
      assert.ok(next.undo());assert.equal(query(),expected);
    }finally{next.close()}
    emit('dispatch',{...info(),file,hash:sha(bytes),first,second,divergence,completed,before,revised,digest:sha(read(join(out,revised)))});
  }finally{s.close()}
});
