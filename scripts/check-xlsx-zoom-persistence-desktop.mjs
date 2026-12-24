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
import {readFileSync,writeFileSync,existsSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {sha} from './xlsx-function-roundtrip.mjs';

const review='xlsx-04-tables-validation-review.xlsx',multi='xlsx-01-operations-workbook.xlsx';
export const zoomSaveFixtures=[multi,review];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const tab=sheet=>'.worksheet-tab[aria-label="'+sheet+'"]';
const top=name=>'.worksheet-grid-controls button[aria-label="'+name+'"]';
const zoom='.sheet-status-tools .zoom-controls:not([hidden]) input[data-zoom]';
const readerZoom='.document-reading-controls .zoom-controls:not([hidden]) input[data-zoom]';
const quick=name=>'.office-quick-actions button[aria-label="'+name+'"]:not(:disabled)';
const dialog='dialog.sheet-zoom-dialog:not(.sheet-zoom-warning)[open]';
const picker='dialog.path-picker[open]';
const dest='fitted-copy.xlsx';
export async function checkZoomSave({openOffice,evaluate,ui,until,mouseClick,hit,activeDocument,host,pressEnter,resize,
  shot,savedChecklistSamples,project,call,toggleMax,valueOf,reopenSavedOffice}){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const read=(s,prop='value')=>evaluate(ui(s)+'?.'+prop);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const tap=async s=>{await wait(s);await frames();await mouseClick(s);await frames()};
  const status=async()=>{
    const {cursor,revision,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {cursor,revision,dirty};
  };
  const trace={steps:[]};
  const path=file=>join(project,file);
  const digest=file=>sha(readFileSync(path(file)));
  const readZoom=file=>{
    const entries=unzipSync(readFileSync(path(file)));
    return Object.keys(entries).filter(k=>/^xl\/worksheets\/sheet\d+.xml$/u.test(k)).sort().map(k=>{
      const xml=strFromU8(entries[k]),view=xml.match(/<(?:\w+:)?sheetView\b[^>]*>/u)?.[0]??'';
      return ['zoomScale','zoomScaleNormal'].map(field=>Number(view.match(new RegExp(field+'="([0-9]+)"','u'))?.[1]??100));
    });
  };
  const current=async(sheet,value)=>{
    await wait(tab(sheet)+'[aria-selected="true"]');
    await until(async()=>await read(zoom)===value+'%','zoom '+sheet+' '+value+'%');
    await frames();
  };
  const start=async file=>{
    await openOffice(file,grid);
    if(!await visible(names))await hit('edit workbook','.document-mode[aria-label="编辑"]');
    await wait(names);await frames();await tap('.document-ribbon [data-office-tab="view"]');await wait(top('显示比例'));
  };
  const pic=async(name,file,copy=false)=>{
    await frames();
    const record={name,...await status(),scale:await read(await visible(zoom)?zoom:readerZoom),sheet:await evaluate(ui('.worksheet-tab[aria-selected="true"]')+'.getAttribute("aria-label")'),
      selected:await read(names),sha256:digest(file),native:readZoom(file)};
    if(copy&&savedChecklistSamples)copyFileSync(path(file),join(savedChecklistSamples,name+'.xlsx'));
    trace.steps.push(record);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'zoom-save.json'),JSON.stringify(trace,null,2)+'\n');
    await shot('zoom-save-'+name);console.log('zoom-save '+name);
    return record;
  };
  const activate=async(sheet,value)=>{await tap(tab(sheet));await current(sheet,value)};
  const pressSave=async()=>{
    await evaluate(ui(grid+' textarea.worksheet-cell-input')+'.focus({preventScroll:true})');
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'s',code:'KeyS',
      windowsVirtualKeyCode:83,modifiers:process.platform==='darwin'?4:2});
  };
  const saved=async(file,expected)=>{
    await until(async()=>existsSync(path(file))&&!(await status()).dirty&&JSON.stringify(readZoom(file))===JSON.stringify(expected.map(n=>[n,n])),
      'saved native zoom '+file+' '+expected);
    await wait(names);await frames();
  };
  const fit=async(label,ref)=>{
    const [first,last]=ref.split(':');
    await pressEnter(names,ref);await wait(cell(first)+'.worksheet-active-cell');
    await tap(top('显示比例'));await tap(dialog+' input[value="fit"]');
    const prefill=Number(await read(dialog+' input[type=text]'));
    assert.equal(prefill,400);
    await tap(dialog+' button[aria-label="确定"]');
    const candidate=parseInt(await read(zoom),10);
    await current('Review',candidate);await wait(cell(first)+'.worksheet-active-cell');await wait(cell(last));
    assert.equal(await read(names),first);
    const geometry=await evaluate('(()=>{const g='+ui(grid+' .worksheet-scroll')+',a='+ui(cell(first))+'.getBoundingClientRect(),b='+
      ui(cell(last))+'.getBoundingClientRect(),v=g.getBoundingClientRect(),s=v.width/g.offsetWidth;return {left:a.left-v.left,top:a.top-v.top,'+
      'right:v.left+g.clientWidth*s-b.right,bottom:v.top+g.clientHeight*s-b.bottom,x:g.scrollLeft,y:g.scrollTop}})()');
    for(const key of ['left','top','right','bottom'])assert.ok(geometry[key]>=-1.8,ref+' '+JSON.stringify(geometry));
    trace[label]={ref,prefill,candidate,geometry};await pic(label,review);
    return candidate;
  };
  const saveAs=async()=>{
    await hit('workbook File menu','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('save as','[role=menuitem][aria-label="另存为"]');await wait(picker+' .path-picker-details input');
  };
  try{
    await resize(1728,1000);await start(multi);await current('Summary',100);
    const before=await status();trace.multi=digest(multi);
    await valueOf(zoom,'75');await current('Summary',75);await activate('Readings',100);
    await valueOf(zoom,'125');await current('Readings',125);await activate('Summary',75);await activate('Readings',125);
    assert.deepEqual(await status(),before);await pic('multiDraft',multi);
    await pressSave();await saved(multi,[75,125,100]);await current('Readings',125);
    const committed=await pic('multiSaved',multi,true);
    assert.equal(committed.cursor,before.cursor+1);
    await tap(quick('保存'));await saved(multi,[75,125,100]);assert.equal((await status()).cursor,committed.cursor);
    await tap(quick('撤销'));await current('Readings',100);await activate('Summary',100);
    assert.equal((await status()).cursor,before.cursor);
    await tap(quick('保存'));await saved(multi,[100,100,100]);await pic('undoSaved',multi,true);
    await tap(quick('重做'));await current('Readings',125);await activate('Summary',75);await activate('Readings',125);
    await tap(quick('保存'));await saved(multi,[75,125,100]);await pic('redoSaved',multi,true);
    await toggleMax(false);
    await start(review);await current('Review',100);trace.review=digest(review);
    const clean=await status();await valueOf(zoom,'75');await current('Review',75);
    assert.equal(await fit('small','C4:C7'),333);assert.equal(trace.small.geometry.x,0);assert.equal(trace.small.geometry.y,0);
    await saveAs();await tap(picker+' .path-picker-footer button:not(.path-picker-accept)');
    await until(async()=>!(await visible(picker)),'dismiss cancelled save as');
    assert.deepEqual(await status(),clean);assert.equal(digest(review),trace.review);await pic('cancelled',review);
    await tap(quick('保存'));await saved(review,[333]);await current('Review',333);
    assert.equal((await pic('smallSaved',review,true)).selected,'C4');
    await tap(top('100%'));await current('Review',100);await tap(quick('保存'));await saved(review,[100]);
    await pic('resetSaved',review,true);
    const ratio=await fit('large','A3:F21');
    assert.ok(ratio>100&&ratio<333);
    assert.ok(trace.large.geometry.y>0&&trace.large.geometry.x===0);
    await saveAs();
    await evaluate('(()=>{const target='+ui(picker+' .path-picker-details input')+';target.value='+JSON.stringify(dest)+
      ';target.dispatchEvent(new Event("input",{bubbles:true}))})()');
    await tap(picker+' .path-picker-accept:not(:disabled)');await saved(dest,[ratio]);
    assert.deepEqual(readZoom(review),[[100,100]]);await pic('copySaved',dest,true);
    await reopenSavedOffice(dest,grid);
    await wait(readerZoom);
    await until(async()=>await read(readerZoom)===ratio+'%','the saved copy opens at the native scale in the reader');
    const opened=await status();
    await pic('reopened',dest);
    const savedCopy=digest(dest);
    await valueOf(readerZoom,'75');await frames();assert.equal(await read(readerZoom),'75%');
    assert.deepEqual(await status(),opened);assert.equal(digest(dest),savedCopy);
    await pic('readOnly',dest);
    console.log('Worksheet zoom save passed');
  }catch(error){await shot('zoom-save-failure').catch(()=>{});throw error}
}
