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
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {session} from './check-docx-shape-drawing-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {book,modelCopy,modelState,checkModel,verifyModel,dimensions} from './docx-model-object.mjs';

export {book};
export const local=c=>exercise(c,false);
export const missing=c=>exercise(c,true);

async function exercise(c,missing){
  const tag=missing?'model-poster':'model-local';
  const source=assertTestCopy(c.project,book[0]);
  const file=join(c.project,book[0]),input=modelCopy(readFileSync(file),{missing});
  writeFileSync(file,input);
  const {t,d,draw,wait,history,note}=await session(c,tag,book[0]);
  const frame=' [data-word-model="73"]';
  const active='.document-body .office-page'+frame;
  const image=async(selector,stage)=>{
    await d.observe(selector);
    await d.node(selector,'n.scrollIntoView({behavior:"instant",block:"center"})');
    await c.until(()=>d.node(selector,'n?.querySelector("img")?.naturalWidth>0'),'model raster loaded '+stage);
    await d.idle();
    const view=await d.node(selector,'(()=>{const img=n.querySelector("img");return {size:[img.naturalWidth,img.naturalHeight],bounds:[n.offsetWidth,n.offsetHeight],summary:n.getAttribute("aria-description")}})()');
    assert.deepEqual(view.size,[320,224]);
    for(const [i,points] of [dimensions.width,dimensions.height].entries())assert.ok(Math.abs(view.bounds[i]-points*4/3)<1);
    assert.ok(view.summary.includes('36°')&&view.summary.includes('光源 2')&&view.summary.includes('25%'));
    assert.ok(view.summary.includes(missing?'模型不可用':'内嵌模型'));
    note(stage+'-display',view);await c.shot(tag+'-'+stage);
    return view;
  };
  const inspect=async(stage,removed)=>{
    const value=modelState(await draw('73'));checkModel(value,missing,removed);note(stage,value);
    const visible=await image(active,stage);
    return {value,visible};
  };
  const a=await inspect('before',false),depth=(await d.status()).cursor;
  const point=await c.mousePoint(active);
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
    {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  const action='.menu [role^=menuitem][aria-label="移除动画属性 Display"]';
  await d.observe(action);await c.shot(tag+'-menu');await d.click(action);await wait(depth+1);await d.idle();
  const b=await inspect('removed',true);assert.deepEqual(a.visible,b.visible);
  await history('撤销',depth);assert.deepEqual(await inspect('undo',false),a);
  await history('重做',depth+1);assert.deepEqual(await inspect('redo',true),b);
  await d.click('.office-file-menu');await d.click('[role=menuitem][aria-label="打印预览"]');
  const print='.word-print-preview[open] .word-print-sheets .word-print-paper'+frame;
  assert.deepEqual(await image(print,'preview'),b.visible);
  await d.press('Escape','Escape',27);
  await c.until(()=>c.evaluate('!document.querySelector(".word-print-preview[open]")'),'close print preview');
  await t.pages('edited');await t.reopen();await t.pages('cold');
  assert.deepEqual(await inspect('reopened',true),b);
  const saved=readFileSync(file);
  note('retained',{proof:verifyModel(saved,input),source:source.hash,current:source.check()});
  writeFileSync(join(c.savedChecklistSamples,tag+'-saved.docx'),saved);
  if (missing)c.passed('OX-104');
  else c.passed('OX-098','OX-105','OX-106');
}
