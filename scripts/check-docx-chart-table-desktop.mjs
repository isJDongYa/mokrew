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
import {book,tableCopy,verifyPart,checkTable,initial,grid} from './docx-chart-table.mjs';

export {book};
export async function table(c){
  const source=assertTestCopy(c.project,book[0]),file=join(c.project,book[0]),input=tableCopy(readFileSync(file));
  writeFileSync(file,input);
  const {d,t,history,note,wait}=await session(c,'chart-table',book[0]);
  const current=async()=>grid((await t.read({scope:'charts',id:'11'})).chart);
  const frame='.document-body .office-page [data-word-chart="11"]';
  const panel='[role=dialog][aria-label="图表附表 Zones"]';
  const show=async tag=>{
    await d.observe(frame);await d.node(frame,'n.scrollIntoView({behavior:"instant",block:"center"})');await d.idle();
    const p=await c.mousePoint(frame);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...p,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    const menu='.menu [role^=menuitem][aria-label="图表附表 Zones"]';
    await d.observe(menu);await c.shot('chart-table-'+tag+'-menu');await d.click(menu);await d.observe(panel);
    const state=await current();
    const display=await d.node(panel,'({columns:Array.from(n.querySelectorAll("[data-column-id]"),x=>Number(x.dataset.columnId)),rows:Array.from(n.querySelectorAll("[data-row-id]"),r=>[Number(r.dataset.rowId),...Array.from(r.cells).slice(1).map(cell=>cell.textContent)])})');
    assert.deepEqual(display,{columns:state.columns.map(col=>col.id),rows:state.rows.map(row=>[row.id,...row.cells])});
    note(tag,{display,state});await c.shot('chart-table-'+tag);return state;
  };
  assert.deepEqual(await current(),initial);
  let depth=(await d.status()).cursor;
  for(const [op,id,label] of [
    ['insertColumn',0,'在第 1 列后插入'],['moveRowUp',12,'第 2 行上移'],['copyRow',30,'复制第 2 行'],['moveRowDown',12,'第 1 行下移'],
  ]){
    const a=await show(op);
    await d.click(panel+' button[aria-label="'+label+'"]:enabled');await wait(depth+1);await d.idle();
    const b=await current();checkTable(a,b,op,id);
    await history('撤销',depth);assert.deepEqual(await current(),a);
    await history('重做',++depth);assert.deepEqual(await current(),b);
    note(op+'-done',{depth,after:b});
  }
  const final=await current();
  await t.pages('edited');await t.reopen();await t.pages('cold');
  assert.deepEqual(await current(),final);
  const saved=readFileSync(file);
  note('retained',{source:source.hash,current:source.check(),proof:verifyPart(input,saved)});
  writeFileSync(join(c.savedChecklistSamples,'chart-table-saved.docx'),saved);
  c.passed('OX-082','OX-086');
}
