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
import { documentCheck, buildId } from '../document-check.mjs';
// Compare the evaluator's claims to its actual returns, then inspect the published AST receipt.
import assert from 'node:assert/strict';
import { sha } from '../xlsx-function-roundtrip.mjs';
import { join } from 'node:path';
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

test('Match scheduled formula work to returned results after each edit', () => {
  const check=documentCheck('xlsx', 'evaluation-events');
  const root=check.fixtures;
  const out=check.output;
  const build=buildId();
  const sheetId='workbook:sheet:1',name='arch07-resaved-0fafcfcc5efc.xlsx';
  const input=read(join(root,name));
  assert.equal(sha(input),'0fafcfcc5efc91e0a59eaec313a6532929f193514fba1ac3332cff7ff6c120ac');
  let stages,claims,returns,pending,trace;
  function reset(){stages=[];claims=[];returns=[];pending=[];trace=[]}
  function observe(event){
    if(event.stage==='claimed'){
      claims.push(event.key);
      if(!event.ready)pending.push(event.key);
    }else if(event.stage==='evaluated')returns.push(event.key);
    else stages.push(event);
    if(['C1','F1','G1','H1','I1'].includes(event.key?.split('!').at(-1)))
      trace.push({...event,position:claims.length+returns.length});
  }
  reset();
  const s=open(name,input,{preview:false,calculateOnOpen:false,observeCalculation:observe});
  const q=(scope,cell='C1')=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,cell}}).xlsx;
  const readState=()=>({generation:s.state().generation,revision:s.state().revision,dirty:s.state().dirty,
    receipt:q('calculation'),summary:q('cell','I1').cell.value});
  const records={name,build,original:sha(input),passes:[]};
  const values=()=>new Map(s.ast().worksheets.get(sheetId).cells.filter(c=>c.formula).map(c=>[c.reference,c.content.value]));
  function execute(label,command,count,difference){
    const before=readState(),prior=values(),root=s.ast();
    reset();
    const tx=s.apply(command);
    const after=readState();
    const current=values();
    const delta=[...current].filter(([key,v])=>prior.get(key)!==v).length;
    assert.equal(current.size,98311);
    assert.equal(delta,difference,label);
    assert.deepEqual(stages.map(k=>k.stage),['bound','propagated','complete']);
    assert.equal(stages[0].formulas,98311);
    assert.equal(stages[1].targets,count);
    assert.equal(new Set(claims).size,claims.length);
    assert.equal(new Set(returns).size,returns.length);
    assert.deepEqual([...claims].sort(),[...returns].sort());
    assert.equal(stages[2].executions,returns.length);
    assert.equal(after.receipt.executions,returns.length);
    assert.equal(after.receipt.evaluationEpoch,before.receipt.evaluationEpoch+1);
    for(const addr of ['F1','G1','H1']){
      const at=returns.indexOf(sheetId+'!'+addr),end=returns.indexOf(sheetId+'!I1');
      assert.ok(at>=0&&at<end,label+' '+addr);
    }
    if(difference===0){
      assert.equal(claims.length,98311);
      assert.deepEqual(pending,[]);
      assert.equal(before.revision,after.revision);
      assert.equal(before.dirty,after.dirty);
      assert.equal(tx.changed,false);
      assert.equal(s.ast(),root);
      assert.equal(after.receipt.execution,'evaluated');
      assert.equal(after.receipt.reason,'explicit');
    }else{
      assert.equal(tx.changed,true);
      assert.equal(after.revision,before.revision+1);
      assert.ok(after.dirty);
    }
    const body={label,before,after,delta,changed:tx.changed,stages,trace,claimed:claims.length,completed:returns.length,
      waitingAtEntry:pending.length,orderMatches:claims.every((k,i)=>k===returns[i])};
    console.log(JSON.stringify({label,delta,targets:count,claims:claims.length,returns:returns.length,
      pending:pending.length,orderMatches:body.orderMatches,history:after.revision,dirty:after.dirty}));
    const output=join(out,label+'.json');
    write(output,JSON.stringify({...body,entries:claims,completions:returns,waiting:pending}));
    records.passes.push({...body,hash:sha(read(output))});
  }
  try{
    const recalc={kind:'workbook.recalculate'};
    const set=(cell,value)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
    execute('fresh',recalc,98311,0);
    assert.equal(sha(s.serialize()),sha(input));
    execute('old-root',set('A1',18),8194,8194);
    execute('new-root',set('B1',122),90118,90118);
    execute('after-edit',recalc,98311,0);
    const sheet=values();
    assert.ok(s.undo());
    assert.ok(s.redo());
    assert.deepEqual(values(),sheet);
    const file='revised.xlsx';
    write(join(out,file),s.serialize());
    const reopened=open(name,read(join(out,file)),{preview:false});
    try{
      const rows=reopened.ast().worksheets.get(sheetId).cells.filter(c=>c.formula);
      assert.deepEqual(new Map(rows.map(c=>[c.reference,c.content.value])),sheet);
      assert.ok(reopened.apply(set('A1',19)).changed);
      assert.ok(reopened.undo());
    }finally{reopened.close()}
    records.saved={file,digest:sha(read(join(out,file)))};
    write(join(out,'stages.json'),JSON.stringify(records,null,2));
  }finally{s.close()}
});
