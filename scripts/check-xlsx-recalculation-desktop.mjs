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
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';

const name='arch07-resaved-0fafcfcc5efc.xlsx';
export const spreadsheetEvaluationFixtures=[name];

export async function checkSpreadsheetEvaluation(ctx){
  const {tree,openOffice,activeDocument,project,savedChecklistSamples,host,ui,evaluate,until,hit,mouseClick,
    shot,gridValue,resize,pressEnter}=ctx;
  const surface='.worksheet-grid:not([hidden])';
  await resize(1680,980);
  await openOffice(name,surface,120000);
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const digest=()=>createHash('sha256').update(readFileSync(join(project,name))).digest('hex');
  const before=digest();
  await hit('enable native sheet commands','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'workbook editing is ready');
  await pressEnter('.worksheet-formula > input:first-child','C1');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==="C1"'),'show Graph!C1');
  await hit('select formula ribbon','.document-ribbon [role=tab][aria-label="公式"]');
  const recalc='.document-ribbon button[aria-label="计算工作簿"]:not(:disabled)';
  await until(()=>evaluate('Boolean('+ui(recalc)+')'),'workbook recalculation is available');
  const start=await status(),events=[];
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace?.id??start.workspaceId,name,input});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return result.value??JSON.parse(result.text);
  };
  const sheetId='workbook:sheet:1';
  const trace=async()=> (await host.runtime.dispatch('document.preview',{
    id,view:'xlsx-agent-ast',selector:{scope:'calculation',sheetId,cell:'C1'},
  })).content.xlsx;
  const snapshot=async label=>{
    const current=await status();
    const reply=await invoke('document_read',{id,xlsx:{scope:'cell',sheetId,cell:'C1'}});
    const value=reply.content.xlsx.cell;
    assert.equal(value.value,122);
    await gridValue('Graph','C1','122');
    assert.equal(reply.document.revision,start.revision);
    assert.deepEqual([current.dirty,current.cursor,current.revision],[false,start.cursor,start.revision]);
    assert.equal(digest(),before);
    const detail=await trace();
    const sample={label,value,detail,dirty:current.dirty,cursor:current.cursor,revision:current.revision};
    events.push(sample);return detail;
  };
  let prior=await snapshot('open');
  for(const actor of ['ui','agent']){
    if(actor==='ui')await mouseClick(recalc);
    else await invoke('document_edit',{id,revision:start.revision,requestId:'same-result',
      command:{kind:'workbook.recalculate'}});
    await until(async()=>(await trace()).evaluationEpoch>prior.evaluationEpoch,'actual calculation from '+actor,120000);
    const receipt=await snapshot(actor);
    assert.equal(receipt.generation,prior.generation);
    assert.equal(receipt.execution,'evaluated');
    assert.equal(receipt.executions,98311);
    assert.equal(receipt.reason,'explicit');
    prior=receipt;
  }
  await shot('confirmed-current-formulas');
  writeFileSync(join(savedChecklistSamples,'recalculation.json'),JSON.stringify({
    name,original:before,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),events,
  },null,2));
}
