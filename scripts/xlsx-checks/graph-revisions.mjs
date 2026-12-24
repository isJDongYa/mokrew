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
import { test } from 'node:test';
import { documentCheck, installed, buildId } from '../document-check.mjs';
// Check both published revisions and the real evaluator's completed-cell order.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { sha } from '../xlsx-function-roundtrip.mjs';
import { join } from 'node:path';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

test('Recalculate both dependency orders through history, reload and edits', async () => {
  const check=documentCheck('xlsx', 'graph-revisions');
  const { calculateXlsxModel } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCalculation.js');

  const name='arch07-input-e6df50ec409d.xlsx';
  const original=join(check.fixtures,name);
  const input=readFileSync(original),out=check.output,sheet='workbook:sheet:1';
  const formula=(cell,text)=>({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text}});
  const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
  const opts={preview:false,calculateOnOpen:true};
  const report={name,build:buildId(),original:sha(input),steps:[]};
  const save=(label,body)=>writeFileSync(join(out,label+'.json'),JSON.stringify(body,null,2)+'\n');
  function log(row){
    console.log(row.step);
    report.steps.push(row);
    save('journal',report);
  }
  const s=open(name,input,opts);
  const key=ref=>sheet+'!'+ref;
  function trace(book,step,root,expected,delayed) {
    const ast=book.ast();
    const graph=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings);
    const order=graph.order.map(address=>address.split('!').at(-1));
    const index=new Map(order.map((v,i)=>[v,i]));
    const value=ref=>graph.results.get(key(ref)).value;
    const ready=(src,dst)=>assert.ok(index.get(src)<index.get(dst),step+' '+src+' before '+dst);
    assert.equal(index.size,98311);
    assert.equal(order.length,index.size);
    assert.equal(value('C1'),expected);
    assert.deepEqual(graph.dependencies(sheet,'C1'),[key(root)]);
    const incoming=['A1','B1'].map(c=>graph.dependents(sheet,c).includes(key('C1')));
    assert.deepEqual(incoming,[root==='A1',root==='B1']);
    const chain=[];
    for(let i=8194;i>=3;i--){
      const cell='B'+i,prev=i===8194?'C1':'B'+(i+1);
      assert.deepEqual(graph.dependencies(sheet,cell),[key(prev)]);
      ready(prev,cell);
      assert.equal(value(cell),expected+8194-i,cell);
      chain.push([cell,index.get(cell),value(cell)]);
    }
    ready('B3','E1');
    assert.equal(value('D1'),value('E1'));
    assert.equal(value('E1'),expected+8191);
    for(const src of ['F1','G1','H1']) ready(src,'I1');
    if(delayed)ready(delayed==='F1'?'G1':'F1',delayed);
    assert.equal(value('I1'),value('F1')+value('G1')+value('H1'));
    const state=book.state(),cell=book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell:'C1'}}).xlsx.cell;
    assert.equal(cell.formula.text,root+'+1');
    assert.equal(cell.value,expected);
    assert.equal(book.ast(),ast);
    save(step,{chain,order});
    log({step,revision:state.revision,generation:state.generation,root,expected,incoming,cell,
      ending:value('D1'),delayed,joins:Object.fromEntries(['F1','G1','H1','I1'].map(k=>[k,[index.get(k),value(k)]]))});
  }
  function saved(label,root,n,delay){
    const bytes=s.serialize(),file=join(out,label+'.xlsx');
    writeFileSync(file,bytes);
    const cold=open(name,readFileSync(file),{preview:false});
    try{
      trace(cold,label+'-cold',root,n,delay);
      assert.ok(cold.apply(set('N1',1)).changed);
      assert.ok(cold.undo());
      log({step:label+'-saved',sha:sha(bytes)});
    } finally {cold.close()}
  }
  try {
    trace(s,'initial','A1',8);
    const originalAst=s.ast();
    const plan=s.prepare(formula('C1','B1+1'));
    assert.equal(plan.status,'ready');
    assert.equal(s.ast(),originalAst);
    assert.equal(s.state().revision,0);
    const result=s.commit(plan.token);
    assert.ok(result.changed);
    assert.equal(s.state().revision,1);
    log({step:'publish',plan:plan.summary,revision:result.revision,changed:result.changedParts,summary:result.summary});
    trace(s,'new-edge','B1',72);
    assert.ok(s.undo());
    trace(s,'undone','A1',8);
    assert.ok(s.redo());
    trace(s,'redone','B1',72);
    saved('new-edge','B1',72);
    const prior=s.prepare(set('B1',121));
    assert.ok(s.undo());
    const updated=s.apply(set('A1',17));
    assert.ok(updated.changed);
    const branch=s.ast();
    assert.throws(()=>s.commit(prior.token),{code:'XLSX_STALE_PLAN'});
    assert.equal(branch,s.ast());
    assert.equal(s.redo(),false);
    trace(s,'branch','A1',18);
    assert.ok(s.undo());assert.ok(s.redo());
    saved('branch','A1',18);
    for(const [dst,src,range] of [['G1','F1','K3:K8194'],['F1','G1','E3:E8194']]){
      // A zero-weight precedent imposes a strict happens-before edge without
      // changing the branch or join value. Exercise both possible orders.
      const command=formula(dst,'SUM('+range+')+0*'+src);
      assert.ok(s.apply(command).changed);
      trace(s,'delay-'+dst,'A1',18,dst);
      assert.ok(s.undo());assert.ok(s.redo());
      saved('delay-'+dst,'A1',18,dst);
      assert.ok(s.undo());
    }
    assert.equal(sha(readFileSync(original)),report.original);
    log({step:'verified'});
  } finally{s.close()}
});
