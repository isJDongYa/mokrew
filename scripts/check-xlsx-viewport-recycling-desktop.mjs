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
import {readFileSync as read,writeFileSync as write} from 'node:fs';

const name='arch07-group-601712a61d8a.xlsx';
export const recyclingFixtures=[name];
const grid='.worksheet-grid:not([hidden])';
const address='.worksheet-formula > input:first-child';
const scroll=grid+' .worksheet-scroll';
const bar='.worksheet-formula-input';
const target=grid+' td[data-cell="D24"]';

export async function checkRecycling({project,tree,host,openOffice,activeDocument,until,hit,pressEnter,shot,
  resize,ui,evaluate,savedChecklistSamples,call,mouseClick}){
  await resize(1460,880);
  await openOffice(name,grid);
  const id=await activeDocument(),sheetId='workbook:sheet:1';
  const digest=()=>createHash('sha256').update(read(join(project,name))).digest('hex');
  const original=digest(),trace=[],build=read(join(tree,'tree-lock.sha256'),'utf8').trim();
  const save=()=>{
    if(savedChecklistSamples)write(join(savedChecklistSamples,'recycling.json'),JSON.stringify({name,original,build,trace},null,2));
  };
  const status=()=>host.runtime.dispatch('document.status',{id});
  const query=async(scope,cell)=>(await host.runtime.dispatch('document.preview',{id,view:'xlsx-agent-ast',selector:{scope,sheetId,cell}})).content.xlsx;
  const view=()=>evaluate(`(()=>{
    const scroller=${ui(scroll)},node=${ui(target)},focus=document.activeElement;
    const rows=Array.from(scroller?.querySelectorAll('td[data-cell]')??[],c=>Number(c.dataset.cell.match(/[0-9]+/)[0]));
    return {top:scroller?.scrollTop,first:Math.min(...rows),last:Math.max(...rows),
      address:${ui(address)}?.value,formula:${ui(bar)}?.value,cell:node?.textContent,
      active:${ui(grid+' .worksheet-active-cell')}?.dataset.cell,
      focus:focus?.className,editor:focus===scroller||focus?.classList.contains('worksheet-cell-input'),
      originalConnected:window.recycleProbe?.isConnected};
  })()`);
  const state=async label=>{
    const {revision,dirty,cursor,historyNode}=await status();
    const calculation=await query('calculation','D24');
    const far=await query('calculation','D132');
    const {cell}=await query('cell','D24');
    const snapshot={revision,dirty,cursor,historyNode,calculation,far,value:cell.value,effective:cell.formulaForms.effective};
    const current=await view();
    trace.push({label,snapshot,current});save();
    console.log(label,JSON.stringify(current));
    assert.equal(snapshot.effective,'A24*2');
    for(const receipt of [calculation,far]){
      assert.equal(receipt.execution,'evaluated');assert.equal(receipt.executions,917);
      assert.equal(receipt.evaluationEpoch,priorEpoch+1);
    }
    assert.equal(digest(),original);assert.equal(dirty,false);
    assert.equal(current.address,'D24');assert.equal(current.formula,'=A24*2');
    assert.ok(current.editor);
    return snapshot;
  };
  await hit('edit the worksheet','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(bar+':not([readonly])')+')'),'worksheet accepts a selection');
  await hit('select formula ribbon','.document-ribbon [role=tab][aria-label="公式"]');
  const priorEpoch=(await query('calculation','D24')).evaluationEpoch;
  await evaluate('window.initialWorksheet='+ui(grid+' td[data-cell]')+';true');
  await mouseClick('.document-ribbon button[aria-label="计算工作簿"]:not(:disabled)');
  await until(async()=>(await query('calculation','D24')).evaluationEpoch>priorEpoch,'establish a full calculation receipt');
  await until(()=>evaluate('!window.initialWorksheet?.isConnected&&Boolean('+ui(grid+' td[data-cell]')+')'),
    'the recalculation publishes a fresh grid before address entry');
  await evaluate('delete window.initialWorksheet');
  await pressEnter(address,'D24');
  await until(async()=>(await view()).active==='D24','select a shared formula');
  await hit('focus the selected formula cell',target);
  await until(async()=>{
    const {active,formula,cell,editor}=await view();
    return active==='D24'&&formula==='=A24*2'&&cell==='44'&&editor;
  },'shared formula, dependent value and keyboard focus have settled');
  await evaluate('window.recycleProbe='+ui(target)+';true');
  const before=await state('selected'),prior=trace[0].current;
  await shot('recycle-before');
  await evaluate(ui(scroll)+'.scrollTop=11000');
  await until(async()=>{
    const s=await view();return s.first>24&&s.originalConnected===false&&!s.active&&s.top>6000;
  },'recycle the previous row and display distant cells');
  assert.deepEqual(await state('evicted'),before);
  await shot('recycle-far');
  await evaluate(ui(scroll)+'.scrollTop='+prior.top);
  await until(async()=>(await view()).active==='D24','restore the active address on a fresh row');
  assert.deepEqual(await state('restored'),before);
  const after=trace.at(-1).current;
  assert.equal(after.originalConnected,false);assert.equal(after.cell,prior.cell);assert.equal(after.focus,prior.focus);
  await shot('recycle-after');
  for(const [key,code,cell] of [['ArrowDown',40,'D25'],['ArrowUp',38,'D24']]){
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
    await until(async()=>(await view()).active===cell,'keyboard focus reached '+cell);
  }
  assert.deepEqual(await state('keyboard'),before);
  await evaluate('delete window.recycleProbe');
}
