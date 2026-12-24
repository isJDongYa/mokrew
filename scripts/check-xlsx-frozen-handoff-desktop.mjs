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
import { frozenEdges } from './xlsx-pane-geometry.mjs';
// Point MOKREW_XLSX_FROZEN_SAMPLES at the handoff cases directory.
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';

const sheet={
  '06':['D4','B4',43,44,45],
  '22':['C4','C4',72,73,74],
  '24':['B5','B4',81,82,83],
  '25':['E6','C6','East','EAST1','EAST2'],
};
const stages=(process.env.MOKREW_XLSX_FROZEN_PHASE??'a1').split(',');
const cases=stages.flatMap(stage=>Object.keys(sheet).sort().map(key=>({stage,key,name:'handoff-'+key+'-'+stage+'.xlsx'})));
export const frozenFixtures=cases.map(({stage,key,name})=>({name,create(path){
  const source=process.env.MOKREW_XLSX_FROZEN_SAMPLES;
  assert.ok(source,'Provide frozen handoff cases directory');
  copyFileSync(join(source,key,stage+'.xlsx'),path);
}}));
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula > input:first-child';
const edit='.worksheet-formula-editing > input:first-child';
const cell=address=>grid+' td[data-cell="'+address+'"]';
export async function checkFrozenHandoff(context){
  const {resize,host,activeDocument,openOffice,toggleMax,until,evaluate,ui,click,mouseClick,pressEnter,shot,
    saveDocument,project,savedChecklistSamples,reopenSavedOffice}=context;
  const wait=selector=>until(()=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)'),selector);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const view=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets[0].view;
  const layout=async()=>evaluate(`(()=>{
    const root=${ui(grid)},scroller=root.querySelector('.worksheet-scroll'),layer=root.querySelector('.worksheet-scaled-pane');
    const fixed=Object.fromEntries(['A1','E5','E8','F12','G13'].map(ref=>{
      const node=root.querySelector('td[data-cell="'+ref+'"]');
      if(!node)return [ref,null];
      const b=node.getBoundingClientRect(),r=scroller.getBoundingClientRect();return [ref,[b.x-r.x,b.y-r.y,b.width,b.height]];
    }));
    const {x,y}=(${frozenEdges})(layer, scroller.getBoundingClientRect());
    return {name:${ui(nameBox)}?.value,input:${ui('.worksheet-formula-input')}?.value,
      active:[...new Set([...root.querySelectorAll('td.worksheet-active-cell')].map(td=>td.dataset.cell))],
      selected:[...new Set([...root.querySelectorAll('td[aria-selected=true]')].map(td=>td.dataset.cell))],
      scroll:[scroller.scrollLeft,scroller.scrollTop],fixed,
      zoom:scroller.currentCSSZoom,
      boundaries:[x?.left + x?.width,y?.top + y?.height]};
  })()`);
  const trace=[];
  const snap=async label=>{
    await frames();
    const dom=await layout(),s=await status(),v=await view();
    trace.push({label,dom,pane:v.pane,selections:v.selections,dirty:s.dirty,revision:s.revision,cursor:s.cursor});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'frozen.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('frozen',label,dom.name,dom.input,dom.active.join(','),dom.scroll,dom.selected.slice(0,6));
    await shot('frozen-'+label);
    return dom;
  };
  const range=(key,r)=>{
    assert.ok(r.active.includes('F12'));
    // Readings 06 hides rows 13–15. Row 13 stays in the saved selection.
    assert.deepEqual(r.selected.sort(),key==='06'?['F12','G12']:['F12','F13','G12','G13']);
    if(key==='06')assert.equal(r.fixed.G13,null);
    assert.ok(r.scroll[1]>0);
    assert.ok(Math.abs(r.fixed.E8[1]-r.boundaries[1])<3,JSON.stringify(r));
  };
  const choose=async(address,last=address)=>{
    await pressEnter(edit,address);
    await wait(cell(last)+(address===last?'.worksheet-active-cell':'[aria-selected=true]'));
    await frames();
  };
  await resize(1728,1000);
  for(const {stage,key,name} of cases){
    const [target,origin,initial,first,second]=sheet[key],prefix=key+'-'+stage;
    const src=join(project,name),original=readFileSync(src);
    await openOffice(name,grid);await wait(nameBox);await frames();
    const firstFrame=await snap(prefix+'-reader');
    const native=await view();
    const after=stage.startsWith('b2')||stage.startsWith('a2');
    assert.equal(native.pane.topLeftCell,after?'E8':origin);
    assert.equal(native.pane.state,'frozen');
    assert.deepEqual([native.pane.xSplit,native.pane.ySplit],after?[4,4]:[origin.charCodeAt(0)-65,Number(origin.slice(1))-1]);
    const prev=stage.startsWith('a3')||stage.startsWith('b3')?second:stage==='source'?initial:first;
    if(after){
      assert.deepEqual(native.selections.find(s=>s.pane==='bottomRight')?.ranges,['F12:G13']);
      range(key,firstFrame);
    }
    else if(stage!=='source'){
      assert.deepEqual(firstFrame.active,[target]);
      assert.equal(firstFrame.name,target);
      assert.equal(firstFrame.input,String(prev));
    }
    assert.equal((await status()).dirty,false);
    if(!await evaluate('Boolean('+ui(edit)+')'))await click('.document-mode[aria-label="编辑"]');
    await wait(edit);await frames();
    const inEdit=await snap(prefix+'-edit');
    if(after)range(key,inEdit);
    else if(stage!=='source')assert.deepEqual(inEdit.active,[target]);
    if(stage==='a1'){
      await choose('E5');
      await click('.document-ribbon [data-office-tab="view"]');
      const control='.document-ribbon button[aria-label="冻结窗格"]';
      await wait(control);await click(control);
      const action='[role^="menuitem"][aria-label="冻结至第4行D列"]';
      await wait(action);await mouseClick(action);
      await until(async()=> (await view()).pane?.topLeftCell==='E5','new pane');
      await wait(grid+'[data-document-revision="'+(await status()).revision+'"]');
      await frames();await choose('F12:G13',key==='06'?'G12':'G13');
      const before=await layout();
      const dy=(before.fixed.E8[1]-before.boundaries[1])/before.zoom;
      assert.ok(dy>0&&Number.isFinite(dy),JSON.stringify(before));
      await evaluate(ui(grid+' .worksheet-scroll')+'.scrollTop+='+dy);
      await frames();
      range(key,await snap(prefix+'-scrolled'));
      await saveDocument();
      const xml=strFromU8(unzipSync(readFileSync(src))['xl/worksheets/sheet1.xml']);
      assert.match(xml,/<(?:\w+:)?pane\b[^>]*topLeftCell="E8"/);
      assert.match(xml,/<(?:\w+:)?selection\b(?=[^>]*activeCell="F12")(?=[^>]*sqref="F12:G13")[^>]*>/);
      if(savedChecklistSamples)copyFileSync(src,join(savedChecklistSamples,key+'-scrolled.xlsx'));
      await reopenSavedOffice(name,grid);await wait(nameBox);
      range(key,await snap(prefix+'-reopened'));
    }else{
      await choose(target);
      const selected=await layout();
      assert.equal(selected.input,String(prev));
      assert.equal((await status()).dirty,false);
      assert.deepEqual(readFileSync(src),original);
    }
    await toggleMax(false);
  }
  console.log('Checked frozen handoffs',cases.length);
}
