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
import {book,records,memberCopy,compareMembers} from './docx-member-extensions.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export {book};
export async function remove(c){
  const file=join(c.project,book[0]);
  const source=assertTestCopy(c.project,book[0]);
  const input=memberCopy(readFileSync(file));
  writeFileSync(file,input);
  await installMemoryClipboard(c);
  const {t,d,draw,wait,note,history}=await session(c,'member-extensions',book[0]);
  const frame='.document-body .office-page [data-word-shape-group="109"]';
  const state=async()=>({group:await draw('109'),ink:await draw('70'),picture:await draw('1')});
  const initial=await state(),removed=[];
  assert.deepEqual(initial.group.drawingExtensions.filter(e=>e.memberId),records);
  let before=initial,depth=(await d.status()).cursor;
  const labels={classification:'移除分类标记 111',lineSketchStyleProps:'移除手绘设置 111',hlinkClr:'移除链接配色 111'};
  const visible=async tag=>{
    await d.observe(frame);await d.node(frame,'n.scrollIntoView({behavior:"instant",block:"center"})');await d.idle();
    const actual=await d.node(frame,'({ids:Array.from(n.querySelectorAll("[data-diagram-model]"),q=>q.dataset.diagramModel),width:n.querySelector("img")?.naturalWidth,strokes:n.querySelectorAll(".word-ink svg > *").length})');
    assert.ok(['111','112','113'].every(id=>actual.ids.includes(id)));
    assert.ok(actual.width>0 && actual.strokes>0);
    note(tag,actual);await c.shot('member-'+tag);
  };
  for(const {kind} of records){
    await visible('before-'+kind);
    const p=await c.mousePoint(frame);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...p,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    const selector='.menu [role^=menuitem][aria-label="'+labels[kind]+'"]';
    await d.observe(selector);
    await c.shot('member-'+kind+'-menu');await d.click(selector);await wait(depth+1);await d.idle();
    const current=await state();
    const expected=before.group.drawingExtensions.filter(e=>e.kind!==kind);
    assert.deepEqual(current.group.drawingExtensions,expected);
    assert.deepEqual(current.group.group.items,initial.group.group.items);
    assert.deepEqual(current.picture,initial.picture);assert.deepEqual(current.ink,initial.ink);
    await history('撤销',depth);assert.deepEqual(await state(),before);
    await history('重做',++depth);assert.deepEqual(await state(),current);
    note(kind,{remaining:expected,depth});before=current;removed.push(kind);
  }
  await t.pages('edited');await t.reopen();await t.pages('cold');
  assert.deepEqual(await state(),before);await visible('reopened');
  const out=readFileSync(file),proof=compareMembers(out,input,removed);
  note('retained',{source:source.hash,current:source.check(),proof});
  writeFileSync(join(c.savedChecklistSamples,'members-saved.docx'),out);
  c.passed('OX-103','OX-107','OX-108');
}
