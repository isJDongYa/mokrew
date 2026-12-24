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
import {copyFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {stage,page,editReady,stateOf,doubleClick} from './check-pdf-core-metrics-desktop.mjs';

export const pdfCoreVerticalFixtures=['pdf-core-mokrew-k097-vertical-punctuation-20261214-30f6.pdf'];
export async function checkPdfCoreVerticalDesktop(ctx){
  const {ui,evaluate,call,until,shot,hit,project,savedChecklistSamples,saveDocument,reopenSavedOffice}=ctx;
  const [file]=pdfCoreVerticalFixtures;
  await editReady(ctx,file,1);
  const state=()=>stateOf(ctx,1);
  const initial=await state();
  const target=stage(1)+' [data-pdf-vertical-text][data-pdf-inline-text-target]';
  const input='.pdf-inline-text[data-pdf-vertical-editor] .pdf-inline-text-input';
  const point=await until(()=>evaluate(`(()=>{
    const el=[...document.querySelectorAll(${JSON.stringify(target)})].find(i=>i.textContent==='山水。');
    if(!el)return;
    const box=el.getBoundingClientRect(),x=box.x+box.width/2,y=box.y+box.height*.5;
    return el.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'原生竖排第二列命中');
  await doubleClick(ctx,point);
  await until(()=>evaluate(ui(input)+'?.value==="山水。"'),'双击进入竖排页内输入');
  assert.equal(await evaluate('getComputedStyle('+ui(input)+').writingMode'),'vertical-rl');
  const select=(i,j)=>evaluate(ui(input)+'.setSelectionRange('+i+','+j+')');
  await select(1,3);
  const polygons='.pdf-inline-selection polygon';
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(polygons)+').length===2'),'两字选区按竖排字形投影');
  await shot('pdf-core-column-selection');
  await call('Input.insertText',{text:'、日月。'});
  const revised='山、日月。';
  await until(()=>evaluate(ui(input)+'?.value==='+JSON.stringify(revised)+' && Boolean('+ui('canvas.pdf-inline-page-preview')+')'),'原生竖排预览');
  await select(2,2);
  const caret=await until(()=>evaluate(`(()=>{
    const el=${ui('.pdf-inline-selection line.pdf-inline-caret')};
    if(!el)return;
    const xy=['x1','y1','x2','y2'].map(k=>Number(el.getAttribute(k)));
    return xy[0]!==xy[2] && xy[1]===xy[3] && xy;
  })()`),'在标点之后显示水平插入光标');
  assert.deepEqual(caret,[204,114,236,114]);
  await shot('pdf-core-column-preview');
  assert.deepEqual(await state(),initial);
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  const ready=async value=>await until(async()=>(await state())[1][0]===value && await evaluate('!'+ui(input)),'提交并检查第二列 '+value);
  await ready(revised);
  const changed=await state();
  assert.deepEqual(changed[1][6].map(g=>g[4]),['0001','0006','0003','0004','0005']);
  for(const i of [0,2,3,4])assert.deepEqual(changed[i],initial[i]);
  for(const [name,expect] of [['撤销',initial],['重做',changed]]){
    await hit(name,'.office-quick-actions button[aria-label="'+name+'"]:enabled');
    await ready(expect[1][0]);
    assert.deepEqual(await state(),expect);
  }
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  assert.deepEqual(await state(),changed);
  await shot('pdf-core-column-reopened');
  const dest=savedChecklistSamples??project;
  copyFileSync(join(project,file),join(dest,'column-reopened.pdf'));
  writeFileSync(join(dest,'columns.json'),JSON.stringify({point,caret,initial,changed}));
  console.log('Measured PDF-K-097 vertical punctuation, projected selection, horizontal caret, undo redo save reopen');
}
