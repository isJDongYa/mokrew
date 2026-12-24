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
import {sha} from './xlsx-function-roundtrip.mjs';

export const selectionZoomFixtures=['xlsx-04-tables-validation-review.xlsx','xlsx-01-operations-workbook.xlsx'];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const tab=sheet=>'.worksheet-tab[aria-label="'+sheet+'"]';
const top=name=>'.worksheet-grid-controls button[aria-label="'+name+'"]';
const bar='.sheet-status-tools .zoom-controls:not([hidden]) ';
const dialog='dialog.sheet-zoom-dialog:not(.sheet-zoom-warning)[open]';
export async function checkSelectionZoom({openOffice,evaluate,ui,until,mouseClick,hit,activeDocument,host,pressEnter,resize,
  shot,savedChecklistSamples,project,call,toggleMax}){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const read=(s,prop='value')=>evaluate(ui(s)+'?.'+prop);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const state=async file=>{
    const {cursor,revision,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {cursor,revision,dirty,sha256:sha(readFileSync(join(project,file)))};
  };
  const trace={steps:[]};
  const current=async(sheet,value)=>{
    await wait(tab(sheet)+'[aria-selected="true"]');
    await until(async()=>await read(bar+'input[data-zoom]')===value+'%','zoom '+sheet+' '+value+'%');
    assert.equal(await read(bar+'input.worksheet-zoom-slider'),String(value));
    await frames();
  };
  const start=async(file,sheet)=>{
    await openOffice(file,grid);
    if(!await visible(names))await hit('edit sheet','.document-mode[aria-label="编辑"]');
    await wait(names);await frames();
    await hit('view tab','.document-ribbon [data-office-tab="view"]');await wait(top('显示比例'));
    await current(sheet,100);
    trace[file]={initial:await state(file)};
  };
  const end=async file=>{
    const record=trace[file];
    record.final=await state(file);
    assert.deepEqual(record.final,record.initial);
    assert.equal(record.final.dirty,false);
  };
  const apply=async n=>{
    await tap(top('显示比例'));
    if(n===125){
      const field=dialog+' input[type=text]';
      await tap(field);await evaluate(ui(field)+'.select()');
      await call('Input.insertText',{text:'125'});
    }else await tap(dialog+' input[type=radio][value="'+n+'"]');
    await frames();
    const scale=Number(await read(dialog+' input[type=text]'));
    assert.ok(scale>=10&&scale<=400);
    await tap(dialog+' button[aria-label="确定"]');
    await until(async()=>!(await visible(dialog)),'close scale window');
    if(n==='fit'){
      assert.equal(scale,400);
      await frames();
      return parseInt(await read(bar+'input[data-zoom]'),10);
    }
    return scale;
  };
  const pic=async(name,sheet,value)=>{
    await current(sheet,value);
    trace.steps.push({name,sheet,value});
    await shot('selection-zoom-'+name);
    console.log('selection-zoom '+name);
  };
  const [review,multi]=selectionZoomFixtures;
  try{
    await resize(1728,1000);
    await start(review,'Review');
    await pressEnter(names,'C5');await wait(cell('C5')+'.worksheet-active-cell');
    await apply(75);await pic('review75','Review',75);
    await pressEnter(names,'C4:C7');await wait(cell('C4')+'.worksheet-active-cell');
    assert.equal(await evaluate(ui(names)+'.getAttribute("aria-description")'),'C4:C7');
    const fitted=await apply('fit');
    await current('Review',fitted);await wait(cell('C4')+'.worksheet-active-cell');await wait(cell('C7'));
    assert.equal(await read(names),'C4');assert.equal(fitted,333);
    assert.equal(await read(grid+' .worksheet-scroll','scrollTop'),0);
    assert.equal(await read(grid+' .worksheet-scroll','scrollLeft'),0);
    trace.fit=await evaluate('(()=>{const a='+ui(cell('C4'))+'.getBoundingClientRect(),b='+ui(cell('C7'))+
      '.getBoundingClientRect(),g='+ui(grid)+'.getBoundingClientRect();return {left:a.left-g.left,top:a.top-g.top,right:g.right-b.right,bottom:g.bottom-b.bottom}})()');
    assert.ok(Object.values(trace.fit).every(n=>n>=-1),JSON.stringify(trace.fit));
    await pic('fitC4C7','Review',fitted);
    await tap(top('100%'));await pic('reset','Review',100);
    await end(review);
    await toggleMax(false);
    await start(multi,'Summary');
    await apply(75);await pic('summary75','Summary',75);
    await tap(tab('Readings'));await pic('readings100','Readings',100);
    await apply(125);await pic('readings125','Readings',125);
    await tap(tab('Summary'));await pic('summaryReturn','Summary',75);
    await tap(tab('Readings'));await pic('readingsReturn','Readings',125);
    await end(multi);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'selection-zoom.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('Selection and per-sheet zoom passed');
  }catch(error){await shot('selection-zoom-failure').catch(()=>{});throw error}
}
