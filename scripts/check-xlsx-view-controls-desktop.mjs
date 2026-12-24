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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sha} from './xlsx-function-roundtrip.mjs';

const file='xlsx-04-tables-validation-review.xlsx';
export const viewControlFixtures=[file];
const grid='.worksheet-grid:not([hidden])',cell=ref=>grid+' td[data-cell="'+ref+'"]';
const top='.worksheet-grid-controls',bottom='.worksheet-view-switches';
const command=(name,parent=top)=>parent+' button[aria-label="'+name+'"]';
const names='.worksheet-formula-editing > input:first-child',formula='.worksheet-formula-editing .worksheet-formula-input';
const menu='.worksheet-highlight-menu';
export async function checkViewControls(context) {
  try {await exercise(context)}
  catch(error) {await context.shot('views-failure').catch(()=>{});throw error}
}

async function exercise({resize,openOffice,pressEnter,mouseClick,evaluate,ui,until,shot,call,activeDocument,
  project,host,savedChecklistSamples,saveDocument,reopenSavedOffice}){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const wait=selector=>until(()=>evaluate('!!'+ui(selector)+'?.getClientRects().length'),'visible '+selector);
  const tap=async selector=>{await wait(selector);await mouseClick(selector);await frames()};
  const state=async()=>{
    const {cursor,revision,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {cursor,revision,dirty,sha256:sha(readFileSync(join(project,file)))};
  };
  const report={file,steps:[]};
  const metrics=()=>evaluate(`(()=>{
    const g=${ui(grid)},a=${ui(cell('A3'))},v=g.getBoundingClientRect(),b=a.getBoundingClientRect(),s=g.querySelector('.worksheet-scroll');
    const fill=ref=>{const n=g.querySelector('td[data-cell="'+ref+'"]');if(!n)return null;
      const style=getComputedStyle(n);return [style.backgroundColor,style.boxShadow,style.backgroundImage]};
    return {active:g.querySelector('.worksheet-active-cell')?.dataset.cell, name:${ui(names)}?.value,formula:${ui(formula)}?.value,
      scroll:[s.scrollLeft,s.scrollTop],origin:[b.left-v.left,b.top-v.top],view:[innerWidth,innerHeight,outerWidth,outerHeight],full:!!document.fullscreenElement,
      grid:[v.x,v.y,v.width,v.height],headings:g.dataset.headings,gridlines:g.dataset.gridlines,
      corner:!!g.querySelector('.worksheet-corner')?.getClientRects().length,
      surface:getComputedStyle(g).backgroundColor,title:fill('A3'),column:fill('C3'),row:fill('H5'),off:fill('H6'),adjacent:fill('D3'),
      color:getComputedStyle(g).getPropertyValue('--worksheet-highlight').trim(),
      mode:g.hasAttribute('data-page-preview')?'分页预览':g.hasAttribute('data-paper-layout')?'页面布局':'普通'};
  })()`);
  const snap=async(id,ref='C5')=>{
    await wait(cell(ref)+'.worksheet-active-cell');
    await frames();
    const data=await metrics();
    assert.equal(data.name,ref);assert.equal(data.formula,ref==='C5'?'17.6':'Pending');
    report.steps.push({id,...data});console.log('view',id);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'views.json'),JSON.stringify(report,null,2)+'\n');
    await shot('views-'+id);return data;
  };
  const viewTab='.document-ribbon [data-office-tab="view"]';
  const enter=async()=>{
    if(!await evaluate('!!'+ui(names)))await tap('button.document-mode[aria-label="编辑"]');
    await wait(names);await pressEnter(names,'C5');await wait(cell('C5')+'.worksheet-active-cell');
    await tap(viewTab);await wait(command('普通'));
  };
  await resize(1728,1000);await openOffice(file,grid);await enter();
  report.before=await state();
  const initial=await snap('normal');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('.worksheet-view-checks button'),b=>b.getAttribute('aria-label'))`),['编辑栏','网格线','行号列标','任务窗格']);
  const labels=(selector,pressed=false)=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(selector)})).filter(n=>!${pressed}||n.getAttribute('aria-pressed')==='true').map(n=>n.getAttribute('aria-label'))`);
  const primary=top+' .worksheet-view-mode',secondary=bottom+' button';
  assert.deepEqual(await labels(primary),['普通','分页预览','页面布局','护眼模式','高亮行列']);
  assert.deepEqual(await labels(secondary),['普通','页面布局','分页预览']);
  assert.ok(await evaluate(ui(command('自定义视图'))+'.disabled'));
  for(const [parent,names] of [[top,['分页预览','页面布局','普通']],[bottom,['页面布局','分页预览','分页预览','普通']]]){
    for(const mode of names){
      await tap(command(mode,parent));
      const row=await snap((parent===top?'top':'bottom')+report.steps.length);
      assert.equal(row.mode,mode);assert.deepEqual(row.scroll,initial.scroll);
      assert.deepEqual(await labels(primary,true),[mode]);assert.deepEqual(await labels(secondary,true),[mode]);
    }
  }
  await tap(command('护眼模式'));
  const eye=await snap('eye');
  assert.equal(eye.surface,'rgb(204, 232, 207)');assert.deepEqual(eye.title,initial.title);
  await tap(command('护眼模式'));
  assert.equal((await snap('eye-off')).surface,initial.surface);
  await tap(command('高亮行列'));
  const on=await snap('on');
  assert.notDeepEqual(on.row,initial.row);assert.notDeepEqual(on.column,initial.column);
  assert.deepEqual(on.off,initial.off);assert.deepEqual(on.adjacent,initial.adjacent);
  await tap(cell('D5'));
  const moved=await snap('moved','D5');
  assert.notDeepEqual(moved.adjacent,initial.adjacent);assert.deepEqual(moved.column,initial.column);
  await tap(command('高亮颜色'));await wait(menu);
  assert.equal((await labels(menu+' .worksheet-highlight-swatch')).length,40);
  assert.ok(await evaluate(ui(menu)+'.scrollWidth<='+ui(menu)+'.clientWidth+1'));
  await snap('palette','D5');
  await tap(command('#8ee9ff',menu));
  const blue=await snap('blue','D5');
  assert.equal(blue.color,'#8ee9ff');assert.notDeepEqual(blue.row,moved.row);
  await tap(cell('C5'));const cyan=await snap('cyan');
  assert.notDeepEqual(cyan.column,on.column);assert.deepEqual(cyan.adjacent,initial.adjacent);
  await tap(command('高亮行列'));
  assert.deepEqual((await snap('off')).row,initial.row);
  await tap(command('高亮颜色'));await tap(command('默认',menu));
  assert.deepEqual((await snap('default')).row,on.row);
  await tap(command('高亮颜色'));await wait(command('其他颜色(M)…',menu));
  // Simulate the OS color picker's committed value without opening a system-wide modal.
  await evaluate(`(()=>{const input=${ui('.worksheet-highlight input[type=color]')};
    input.addEventListener('click',e=>{e.preventDefault();input.value='#ceedff';input.dispatchEvent(new Event('change',{bubbles:true}))},{once:true})})()`);
  await tap(command('其他颜色(M)…',menu));
  assert.equal((await snap('custom')).color,'#ceedff');
  await tap(command('高亮颜色'));await tap(command('默认',menu));await tap(command('高亮行列'));
  assert.deepEqual(await state(),report.before);
  for(const method of ['escape','button']){
    const ref=method==='escape'?'D5':'C5';
    await tap(cell(ref));await tap(command('全屏显示'));
    await wait('.worksheet:fullscreen .worksheet-exit-fullscreen');
    await until(()=>evaluate(ui(grid)+'.getBoundingClientRect().x===0'),'fullscreen covers the side rail');
    await wait(formula);await wait('.worksheet:fullscreen .worksheet-tab');
    const full=await snap(method+'-full',ref);
    assert.ok(full.full);const formulaBottom=await evaluate(ui('.worksheet-formula')+'.getBoundingClientRect().bottom');
    assert.ok(full.grid[1]>=formulaBottom && full.grid[1]-formulaBottom<10);
    if(method==='escape'){
      for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    }else await tap('.worksheet-exit-fullscreen');
    await until(()=>evaluate('!document.fullscreenElement&&innerWidth==='+initial.view[0]+'&&innerHeight==='+initial.view[1]),'restore viewport');
    const after=await snap(method+'-back',ref);
    assert.deepEqual(after.view,initial.view);assert.deepEqual(after.scroll,initial.scroll);
  }
  report.after=await state();
  assert.deepEqual(report.after,report.before);
  const headings=command('行号列标','.document-ribbon'),lines=command('网格线','.document-ribbon');
  const switchHeadings=async enabled=>{
    await tap(headings);
    await wait(grid+'[data-headings="'+enabled+'"]');
    await wait(headings+'[aria-pressed="'+enabled+'"]');
    const row=await snap(enabled?'headings-on':'headings-off');
    assert.equal(row.corner,enabled);assert.deepEqual(row.scroll,initial.scroll);
    if(enabled)assert.deepEqual(row.origin,initial.origin);
    else {assert.ok(initial.origin[0]>row.origin[0]);assert.ok(initial.origin[1]>row.origin[1]);assert.equal(row.origin[0],0)}
  };
  await switchHeadings(false);await saveDocument();
  if(savedChecklistSamples)copyFileSync(join(project,file),join(savedChecklistSamples,'hidden.xlsx'));
  await reopenSavedOffice(file,grid);await enter();
  assert.equal((await snap('headings-reopen')).headings,'false');
  await switchHeadings(true);
  for(const enabled of [true,false]){
    await tap(lines);await wait(grid+'[data-gridlines="'+enabled+'"]');
    assert.deepEqual((await snap('lines-'+enabled)).title,initial.title);
  }
  await saveDocument();
  if(savedChecklistSamples)copyFileSync(join(project,file),join(savedChecklistSamples,'restored.xlsx'));
  await reopenSavedOffice(file,grid);await enter();
  const restored=await snap('restored');
  assert.equal(restored.headings,'true');assert.deepEqual(restored.origin,initial.origin);
  assert.equal(restored.gridlines,initial.gridlines);
  console.log('Worksheet view controls passed');
}
