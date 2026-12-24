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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fixture,inputName,baseName,intact} from './docx-gvml-fixture.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const sources=[baseName];
const paper='.document-body .office-page ';
const frame=paper+'[data-word-shape-group="109"]';
const picture=paper+'[data-word-picture="1"]';
const context=label=>'.menu [role^=menuitem][aria-label="'+label+'"]';
export async function gvml(c){
  const input=join(c.project,baseName);
  const source=fixture(readFileSync(input));
  writeFileSync(input,source);
  writeFileSync(join(c.savedChecklistSamples,inputName),source);
  await installMemoryClipboard(c);
  const {t,d,draw,note,history,wait}=await session(c,'gvml',baseName);
  const state=async()=>({group:await draw('109'),picture:await draw('1'),ink:await draw('70')});
  const show=async s=>{await d.observe(s);await d.node(s,'n.scrollIntoView({behavior:"instant",block:"center"})');await d.idle()};
  const painted=async (tag,ink)=>{
    await show(frame);
    const display=await d.node(frame,`(()=>{
      const b=n.getBoundingClientRect();
      return {w:b.width,h:b.height,ids:[...n.querySelectorAll('[data-diagram-model]')].map(i=>i.dataset.diagramModel),
        picture:n.querySelector('img')?.naturalWidth,trace:n.querySelectorAll('.word-ink svg > *').length};
    })()`);
    note(tag,{display});assert.equal(display.w,400);assert.ok(Math.abs(display.h-133.33)<1);
    assert.ok(display.ids.includes('111')&&display.ids.includes('112')&&display.picture>0);
    assert.equal(display.trace>0,ink);assert.equal(display.ids.includes('113'),ink);
    await c.shot('gvml-'+tag);
  };
  const original=await state();let current=original,depth=(await d.status()).cursor;
  note('original',original);
  assert.deepEqual(original.group.drawingExtensions.map(e=>e.kind),['isCanvas','contentPart']);
  assert.equal(original.picture.drawingExtensions[0].kind,'shadowObscured');
  await painted('opening',true);
  for(const [kind,label,target] of [
    ['isCanvas','移除画布标记',frame],['contentPart','移除内容引用 Ink record',frame],['shadowObscured','移除阴影遮挡设置',picture]]){
    if(target===picture)await d.selected('1');else await show(target);
    const p=await c.mousePoint(target===picture?target+' .word-picture-surface':target);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...p,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await d.observe(context(label));
    await c.shot('gvml-'+kind+'-menu');await d.click(context(label));
    await wait(depth+1);await d.idle();
    const after=await state();note(kind,after);
    const get=model=>[...(model.group.drawingExtensions??[]),...(model.picture.drawingExtensions??[])];
    assert.deepEqual(get(after),get(current).filter(e=>e.kind!==kind));
    assert.deepEqual(after.ink,original.ink);
    const expected=original.group.group.items[0].items.slice(0,kind==='isCanvas'?3:2);
    assert.deepEqual(after.group.group.items[0].items,expected);
    assert.equal(after.picture.resourceId,original.picture.resourceId);
    await history('撤销',depth);assert.deepEqual(await state(),current);
    await history('重做',++depth);assert.deepEqual(await state(),after);
    current=after;
    await painted(kind,kind==='isCanvas');
  }
  await t.pages('edited');await t.reopen();await t.pages('cold');
  assert.deepEqual(await state(),current);await painted('reopened',false);
  await show(paper+'[data-word-ink="70"]');await c.shot('gvml-independent-ink');
  const kept=intact(source,readFileSync(input));note('retained',{kept});
  c.passed('OX-002','OX-009','OX-011');
}
