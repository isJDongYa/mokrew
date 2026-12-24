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
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {book,themeCopy,family,obsoleteId,themeState,checkTheme} from './docx-theme-identity.mjs';

export {book};
const project=w=>({sections:w.sections.map(s=>s.pageLayout),theme:themeState(w),text:w.blocks.map(b=>b.text)});
export async function identity(c){
  let input;
  const key='theme-identity';
  const d=await layoutRibbonScenario(c,key,book[0],project,file=>{
    input=themeCopy(readFileSync(file));
    writeFileSync(file,input);
    writeFileSync(join(c.savedChecklistSamples,key+'-input.docx'),input);
  });
  const information=async(tag,old)=>{
    await d.choose(1,3);
    const menu=await d.open('layout','文档主题',tag);
    assert.equal(menu.some(([name])=>name==='移除旧主题标识'),old);
    await d.click('.menu[role=menu] button[aria-label="主题信息"]:enabled');
    const panel='[role=dialog][aria-label="主题信息"]';
    await d.observe(panel);
    const rows=await c.evaluate('Array.from(document.querySelector('+JSON.stringify(panel)+').querySelectorAll("dd"),n=>n.textContent)');
    const current=themeState(await d.word());
    assert.deepEqual(rows,[family.name,family.id,family.variantId,current.colorName,current.fontName,...(old?[obsoleteId]:[])]);
    d.note(tag+'-details',{rows});await c.shot(key+'-'+tag+'-details');
    await d.click(panel+' button[aria-label="关闭"]');
  };
  const initial=themeState(d.original);
  assert.deepEqual(initial,{family,obsoleteId,colorName:'Office',fontName:'Office',accent:'156082',runs:['#7A283D','#156082']});
  const cursor=(await d.status()).cursor;
  await information('initial',true);assert.equal((await d.status()).cursor,cursor);
  const execute=async(tag,action,expected,remove)=>{
    await d.choose(1,3);
    const {after}=await d.edit(tag,()=>d.action('layout',remove?'文档主题':'主题配色',action,tag));
    assert.deepEqual(themeState(after),expected);
    const {w}=await d.cold(tag,true);
    assert.deepEqual(themeState(w),expected);
    const disk=readFileSync(join(c.project,book[0]));
    const proof=checkTheme(disk,input,{remove});
    d.note(tag+'-parts',proof);writeFileSync(join(c.savedChecklistSamples,key+'-'+tag+'.docx'),disk);
    input=disk;
  };
  const changed={...initial,accent:'28427C',colorName:'Ink blue',runs:['#7A283D','#28427C']};
  await execute('palette','墨蓝',changed,false);
  await information('overrides',true);
  await execute('removed','移除旧主题标识',{...changed,obsoleteId:undefined},true);
  await information('confirmed',false);
  d.finish('OX-013','OX-014');
}
