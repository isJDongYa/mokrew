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
export const painterFixtures=homeFixtures;

export async function checkPainterOptions(ctx) {
  const {click,tool,grid,ui,evaluate,menu,select,status,wait,gone,esc,read,roundtrip,bar,until,painted,shot,finish,prove}=await homeTools(ctx,'painter-options');
  const cell=ref=>grid+' td[data-cell="'+ref+'"]';
  const choices=grid+' button.worksheet-painter-options:not([hidden])';
  const destination=async(ref)=>{
    await select('C5');await click(tool('格式刷'));await wait(grid+'[data-format-painter=once]');
    await click(cell(ref));await wait(choices);
  };
  const put=async(ref,data)=>{
    await select(ref);
    const before=await status();await ctx.pressEnter(bar,data);
    await until(async()=>(await status()).cursor===before.cursor+1,'input '+ref);await painted();
  };
  const data=async(...refs)=>{
    const cells=await read();
    return refs.map(ref=>cells[ref]?.style?.color??'').join('|');
  };
  const one=async ref=>(await read())[ref]?.style?.color??'';
  const fill=await one('C5');
  assert.equal(fill,'#18354B');
  const original=await one('H4');
  await destination('H4');
  assert.equal((await read()).H4.occupied,false);
  await shot('painter-button');
  await click(choices);await wait(menu('连续使用格式刷'));
  const items=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>b.ariaLabel)');
  assert.deepEqual(items,['连续使用格式刷','应用到下方连续区域','应用到相同内容区域']);
  await shot('painter-menu');await esc();
  await roundtrip(original,fill,()=>one('H4'));
  for (const [ref,value] of Object.entries({H5:'Brush',H6:'Other',H7:'Last',H9:'Unchanged',J4:'Same',J5:'Different',J6:'Same',K5:'Same'})) await put(ref,value);
  await destination('H5');
  const prior=await data('H5','H6','H7'),after=[fill,fill,fill].join('|');
  await click(choices);await click(menu('应用到下方连续区域'));
  await roundtrip(prior,after,()=>data('H5','H6','H7'));
  assert.notEqual(await one('H9'),fill);
  await destination('J4');
  const previous=await data('J4','J6','K5');
  await click(choices);await click(menu('应用到相同内容区域'));
  await roundtrip(previous,after,()=>data('J4','J6','K5'));
  assert.notEqual(await one('J5'),fill);
  await destination('K7');await click(choices);await click(menu('连续使用格式刷'));
  await wait(grid+'[data-format-painter=persistent]');
  for (const ref of ['J8','J9']){
    await click(cell(ref));await until(async()=>await one(ref)===fill,ref+' repeats source format');
    await painted();await wait(grid+'[data-format-painter=persistent]');
  }
  await esc();await gone(grid+'[data-format-painter]');await roundtrip('',fill,()=>one('J9'));
  const verify=async()=>{
    const cells=await read();
    const painted=['H4','H5','H6','H7','J4','J6','K5','K7','J8','J9'];
    for(const ref of painted)assert.equal(cells[ref].style.color,fill,ref);
    assert.notEqual(cells.H9.style.color,fill);assert.notEqual(cells.J5.style.color,fill);
    assert.ok(!cells.H4.occupied);assert.equal(cells.H5.value,'Brush');
    assert.equal(cells.H9.value,'Unchanged');assert.equal(cells.K5.value,'Same');assert.equal(cells.J5.value,'Different');
    return {painted,preserved:['H9','J5'],H4:cells.H4.value??'',source:fill};
  };
  await shot('painter-result');
  await prove('U-B02',{items,...await verify()});
  await finish(verify);
}
