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
import {session} from './check-docx-shape-drawing-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {book,overlay} from './docx-chart-table.mjs';
import {chartExtensionCopy,checkMembers,verifyChartInk} from './docx-chart-extensions.mjs';

export {book};
export async function annotations(c){
  const source=assertTestCopy(c.project,book[0]),file=join(c.project,book[0]),input=chartExtensionCopy(readFileSync(file));
  writeFileSync(file,input);
  const {d,t,history,note,wait}=await session(c,'chart-annotations',book[0]);
  const frame='.document-body .office-page [data-word-chart="11"]';
  const inkMenu='.menu [role^=menuitem][aria-label="图表墨迹 Review"]';
  const show=async(label,tag,removed)=>{
    await d.observe(frame);await d.node(frame,'n.scrollIntoView({behavior:"instant",block:"center"})');await d.idle();
    const point=await c.mousePoint(frame);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    const action='.menu [role^=menuitem][aria-label="'+label+'"]';
    await d.observe(action);
    if(removed)assert.equal(await d.node(action,'document.querySelector('+JSON.stringify(inkMenu)+')===null'),true);
    else await d.observe(inkMenu);
    await c.shot('chart-annotations-'+tag+'-menu');
    await d.click(action);
    const panel='[role=dialog][aria-label="'+label+'"]';
    await d.observe(panel);await d.idle();
    return panel;
  };
  const inspect=async(tag,removed=false)=>{
    const state=overlay((await t.read({scope:'charts',id:'11'})).chart);
    checkMembers(state,removed);
    const panel=await show('图表公式 Rate',tag,removed);
    const visible=await d.node(panel,'(()=>{const m=n.querySelector("math"),f=m.querySelector("mfrac");return [m.previousSibling.textContent,...Array.from(f.children,x=>x.textContent),m.nextSibling.textContent,f.getBoundingClientRect().height]})()');
    assert.deepEqual(visible.slice(0,4),['流量＝','27','9','立方米／秒']);assert.ok(visible[4]>0);
    note(tag,{visible,state});await c.shot('chart-annotations-'+tag);
    await d.click(panel+' button[aria-label="关闭"]');await d.idle();
    return state;
  };
  const before=await inspect('before'),depth=(await d.status()).cursor;
  const panel=await show('图表墨迹 Review','ink',false);
  const line=panel+' [data-word-ink="52"] polyline';
  await d.observe(line);
  assert.deepEqual(await d.node(line,'[n.getAttribute("stroke").toLowerCase(),n.getAttribute("points").split(" ").length]'),['#184f80',4]);
  await c.shot('chart-annotations-ink');
  await d.click(panel+' button[aria-label="移除墨迹 Outline"]:enabled');await wait(depth+1);await d.idle();
  const after=await inspect('removed',true);
  assert.deepEqual(after.slice(0,3),before.slice(0,3));
  await history('撤销',depth);assert.deepEqual(await inspect('undo'),before);
  await history('重做',depth+1);assert.deepEqual(await inspect('redo',true),after);
  await t.pages('edited');await t.reopen();await t.pages('cold');
  const edit='button.document-mode[aria-label="编辑"]';
  if(await d.node(edit,'Boolean(n)'))await d.click(edit);
  await d.observe('.document-body .office-page p[data-word-paper-text]');await d.idle();
  assert.deepEqual(await inspect('reopened',true),after);
  const saved=readFileSync(file);
  note('retained',{source:source.hash,current:source.check(),proof:verifyChartInk(saved,input)});
  writeFileSync(join(c.savedChecklistSamples,'chart-annotations-saved.docx'),saved);
  c.passed('OX-010','OX-015');
}
