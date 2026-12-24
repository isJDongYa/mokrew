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

const file='xlsx-04-tables-validation-review.xlsx';
export const taskPaneFixtures=[file];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const active=grid+' td[data-cell="C5"].worksheet-active-cell';
const pane='.office-workspace > .worksheet-task-pane',body=pane+' .worksheet-task-content';
const object=body+' [data-comment-cell="F4"]';
const bubble=grid+' .worksheet-note-bubble[data-note-cell="F4"]:not([hidden])';
const chosen=bubble+'[data-selected-note]';
const tool=(label,parent='.document-ribbon')=>parent+' button[aria-label="'+label+'"]';
const tab=id=>'.document-ribbon [data-office-tab="'+id+'"]';
const toggle=tool('任务窗格');
const properties='.office-properties[data-sheet-properties]:not([hidden])';

export async function checkTaskPane({openOffice,evaluate,ui,until,mouseClick,hit,activeDocument,host,pressEnter,resize,
  shot,savedChecklistSamples,project,call}){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const read=(s,prop='value')=>evaluate(ui(s)+'?.'+prop);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const closed=s=>until(async()=>!(await visible(s)),'closed '+s);
  const tap=async s=>{await wait(s);await frames();await mouseClick(s);await frames()};
  const escape=async()=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await frames();
  };
  const state=async()=>{
    const {cursor,revision,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {cursor,revision,dirty,sha256:sha(readFileSync(join(project,file)))};
  };
  const trace={source:file,steps:[]};
  const pressed=async(s,value)=>until(()=>evaluate(ui(s)+'?.getAttribute("aria-pressed")==="'+value+'"'),s+' pressed '+value);
  const pic=async name=>{
    await wait(active);await frames();
    const result=await evaluate('(()=>{const g='+ui(grid)+',p='+ui(pane)+',a=document.activeElement;return {'+
      'width:g.clientWidth,mode:p?.dataset.pane,overflow:p?.scrollWidth-p?.clientWidth,paneWidth:p?.offsetWidth,'+
      'gridFocus:g.contains(a),focus:a?.className,selected:'+ui(names)+'.value,formula:'+ui('.worksheet-formula-editing .worksheet-formula-input')+'.value,'+
      'comment:!!'+ui(chosen)+',toggle:'+ui(toggle)+'?.getAttribute("aria-pressed")}})()');
    if(result.mode)assert.ok(result.overflow<=1,JSON.stringify(result));
    assert.equal(result.formula,'17.6');
    await shot('task-pane-'+name);
    trace.steps.push({name,...result});
    console.log('task-pane '+name);
    return result;
  };
  try{
    await resize(1728,1000);
    await openOffice(file,grid);
    if(!await visible(names))await hit('edit sheet','.document-mode[aria-label="编辑"]');
    await wait(names);await frames();await pressEnter(names,'C5');await wait(active);
    await tap(tab('view'));await wait(toggle);await pressed(toggle,false);
    for(const name of ['网格线','行号列标','任务窗格'])await wait(tool(name)+'.worksheet-view-check');
    for(const name of ['选择窗格','属性窗格','数据管理'])assert.equal(await visible(tool(name)),false,name);
    trace.initial=await state();
    const initial=await pic('initial');
    await tap(toggle);await wait(object);await pressed(toggle,true);
    assert.equal(await read(object,'textContent'),'Comment 1');
    assert.equal(await evaluate(ui(body)+'.querySelectorAll(".worksheet-task-object").length'),1);
    await pressed(object,false);
    const opened=await pic('opened');
    assert.equal(opened.selected,'C5');assert.ok(opened.width<initial.width);
    await tap(object);await wait(chosen);await pressed(object,true);
    await wait(tool('属性',pane)+':disabled');
    const note=await pic('comment');
    assert.equal(note.selected,'Comment 1');assert.equal(note.gridFocus,true);
    assert.match(await read(chosen,'textContent'),/Check station name|Threaded comment/u);
    await tap(tool('关闭任务窗格',pane));await closed(pane);await pressed(toggle,false);
    const closedNote=await pic('closedComment');
    assert.equal(closedNote.width,initial.width);assert.ok(closedNote.gridFocus&&closedNote.comment);
    await escape();await closed(chosen);assert.equal(await read(names),'C5');
    await tap(toggle);await wait(object);await tap(tool('全部显示',body));await wait(bubble);
    await tap(tool('全部隐藏',body));await closed(bubble);
    await tap(tool('显示 Comment 1',body));await wait(bubble);await tap(tool('隐藏 Comment 1',body));await closed(bubble);
    await tap(tool('数据管理',pane));await wait(pane+'[data-pane="data"]');
    await pressed(toggle,true);await pic('data');
    await tap(tool('选择窗格',pane+' .worksheet-task-rail'));await wait(object);await pressed(toggle,true);
    await tap(tool('固定窗格',pane));await wait(pane+'.floating');
    assert.equal((await pic('floating')).width,initial.width);
    await tap(tool('固定窗格',pane));await wait(pane+':not(.floating)');
    await tap(tool('属性',pane));await closed(pane);await wait(properties);await pressed(toggle,true);
    await pic('properties');
    await tap(toggle);await closed(properties);await pressed(toggle,false);
    await tap(toggle);await wait(object);await pressed(toggle,true);
    await tap(toggle);await closed(pane);await pressed(toggle,false);
    const closedGrid=await pic('closed');
    assert.equal(closedGrid.width,initial.width);assert.ok(closedGrid.gridFocus);
    assert.equal(closedGrid.selected,'C5');
    trace.final=await state();assert.deepEqual(trace.final,trace.initial);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'task-pane.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('Worksheet task pane passed');
  }catch(error){await shot('task-pane-failure').catch(()=>{});throw error}
}
