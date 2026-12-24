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
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export const alignmentFixtures=homeFixtures;

export async function checkCellSpacing(ctx) {
  const {click,tool,select,shot,field,wait,shown,grid,evaluate,ui,until,status,painted,read,bar,value,prove,roundtrip,finish}=await homeTools(ctx,'cell-spacing');
  const ref='H4',phrase='North Pier Outer Bay Tide Beacon',target=grid+' td[data-cell=H4]';
  const measure=()=>evaluate(`(()=>{
    const cell=${ui(target)},bounds=cell.getBoundingClientRect();
    const lines=Array.from(cell.querySelectorAll('.worksheet-cell-line'),n=>{
      const range=document.createRange(); range.selectNodeContents(n);
      const b=range.getBoundingClientRect();
      return {text:n.textContent.trim(),lo:b.left-bounds.left,hi:bounds.right-b.right,width:b.width,
        wordSpacing:parseFloat(getComputedStyle(n).wordSpacing)||0};
    });
    return {width:bounds.width,height:bounds.height,lines};
  })()`);
  const style=async()=>(await read()).H4.style;
  const mode=async()=>(await style()).horizontalMode;
  const indent=async()=>(await style()).indent;
  const label=async()=>(await read()).H4.value;
  const wrap=async()=>(await style()).whiteSpace;
  const initial=(await status()).revision;
  await select(ref);await ctx.pressEnter(bar,phrase);
  await until(async()=>(await status()).revision>initial,'save test phrase');
  await painted();await select(ref);await click(tool('自动换行'));await roundtrip('nowrap','pre-wrap',wrap);
  await select(ref);await click(tool('左对齐'));await roundtrip('general','left',mode);
  const left=await measure();
  const expected=['North','Pier','Outer','Bay Tide','Beacon'];
  assert.deepEqual(left.lines.map(r=>r.text),expected);
  const align=async(button,from,to)=>{
    await select(ref);await painted();await click(tool(button));await roundtrip(from,to,mode);
    await select(ref);assert.equal(await value(bar),phrase);
    const result=await measure();console.log(button,JSON.stringify(result));
    assert.deepEqual(result.lines.map(r=>r.text),expected);return result;
  };
  const distributed=await align('分散对齐','left','distributed');
  assert.ok(Math.abs(distributed.lines[4].lo-distributed.lines[4].hi)<2.5);
  assert.ok(distributed.lines[4].lo-left.lines[4].lo>2);
  assert.ok(distributed.lines[3].wordSpacing>0);
  await shot('cell-distributed');
  const justified=await align('两端对齐','distributed','justify');
  assert.ok(justified.lines[4].lo<6 && justified.lines[4].hi>10);
  assert.ok(justified.lines[3].wordSpacing>0);
  await shot('cell-justified');
  await prove('U-C04',{left,distributed,justified});
  await align('分散对齐','justify','distributed');
  const levels=[];
  let previous=0;
  for(const i of [1,2,1,0]) {
    await select(ref);await painted();await click(tool(i>previous?'增加缩进':'减少缩进'));
    await roundtrip(previous,i,indent);await select(ref);await painted();assert.equal(await label(),phrase);
    const state=await measure();assert.equal(await mode(),"distributed");levels.push({i,...state});console.log('Indent',i,JSON.stringify(state));
    await shot('indent-'+levels.length);previous=i;
  }
  assert.ok(levels[1].lines[0].text.length<5);
  assert.ok(levels[1].height>levels[0].height);
  assert.equal(levels[0].width,levels[1].width);
  assert.deepEqual(levels[3].lines.map(r=>r.text),expected);
  assert.ok(Math.abs(levels[3].height-distributed.height)<=1);
  await prove('U-C06',{levels});
  const han=grid+' td[data-cell=J4] .worksheet-cell-line';
  const spacing=()=>evaluate('parseFloat(getComputedStyle('+ui(han)+').letterSpacing)');
  await select('J4');await ctx.pressEnter(bar,'甲乙丙');
  await until(async()=>(await read()).J4.value==='甲乙丙','CJK text');
  await painted();await select('J4');await click(tool('分散对齐'));
  await roundtrip('general','distributed',async()=>(await read()).J4.style.horizontalMode);
  await wait(han);assert.ok(await spacing()>1);
  await shot('cell-distribution');
  await finish(async()=>{
    if(!await shown(field))await click('.document-mode[aria-label="编辑"]');
    await select(ref);await wait(target);await painted();await wait(han);
    assert.ok(await spacing()>1);
    assert.equal((await read()).J4.value,'甲乙丙');
    assert.equal(await mode(),'distributed');assert.equal(await indent(),0);assert.equal(await label(),phrase);
    const final=await measure();
    assert.deepEqual(final.lines.map(r=>r.text),expected);
    assert.ok(Math.abs(final.lines[4].lo-final.lines[4].hi)<2.5);assert.ok(final.lines[3].wordSpacing>0);
    return {final,letterSpacing:await spacing(),mode:await mode(),indent:await indent(),value:await label()};
  });
}
