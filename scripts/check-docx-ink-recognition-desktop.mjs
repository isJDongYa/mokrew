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
import {book,inkCopy,recognition,state,checkInk} from './docx-ink-recognition.mjs';

export {book};
export async function remove(c){
  const source=assertTestCopy(c.project,book[0]);
  const file=join(c.project,book[0]),input=inkCopy(readFileSync(file));
  writeFileSync(file,input);
  const {t,d,draw,wait,history,note}=await session(c,'ink-recognition',book[0]);
  const frame='.document-body .office-page [data-word-ink="70"]';
  const inspect=async tag=>{
    await d.observe(frame);await d.node(frame,'n.scrollIntoView({behavior:"instant",block:"center"})');await d.idle();
    const lines=await d.node(frame,'Array.from(n.querySelectorAll("svg polyline"),p=>[p.getAttribute("stroke"),p.getAttribute("stroke-width"),p.getAttribute("points")])');
    assert.deepEqual(lines.map(([c,,p])=>[c.toLowerCase(),p.split(" ").length]),[['#256383',4],['#a34732',3]]);
    const current=state((await draw('70')).ink);note(tag,{lines,current});await c.shot('ink-context-'+tag);
    return {lines,current};
  };
  const before=await inspect('before'),depth=(await d.status()).cursor;
  assert.deepEqual(before.current.recognitions,[recognition]);
  const point=await c.mousePoint(frame);
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
    {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  const action='.menu [role^=menuitem][aria-label="移除墨迹识别结果 Gauge"]';
  await d.observe(action);await c.shot('ink-context-menu');await d.click(action);await wait(depth+1);await d.idle();
  const after=await inspect('removed');
  assert.deepEqual(after,{...before,current:{...before.current,recognitions:[]}});
  await history('撤销',depth);assert.deepEqual(await inspect('undo'),before);
  await history('重做',depth+1);assert.deepEqual(await inspect('redo'),after);
  await t.pages('edited');await t.reopen();await t.pages('cold');assert.deepEqual(await inspect('reopened'),after);
  const saved=readFileSync(file);
  const proof=checkInk(saved,input);note('retained',{proof,source:source.hash,current:source.check()});
  writeFileSync(join(c.savedChecklistSamples,'ink-recognition-saved.docx'),saved);
  c.passed('OX-051');
}
