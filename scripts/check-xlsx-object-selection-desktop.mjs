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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
import {targetName,siblingName,shapeName,worksheetImageFixture} from './check-xlsx-worksheet-images.mjs';
export const drawingFixtures=[worksheetImageFixture];
const art=name=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(name)+']';
const photo=art(targetName),peer=art(siblingName);
const group='.worksheet-drawing[data-drawing-kind=group]';
const strip='.sheet-object-strip';
const pane='.office-workspace > .worksheet-task-pane[data-pane=selection]';
const align='.sheet-selection-pane[role=dialog]';
async function setup(ctx,file){
  const t=await homeTools(ctx,file,worksheetImageFixture);
  const {evaluate,ui,click,menu,tool,wait,call,frame,preview,gone,grid}=t;
  const sheet=async()=>(await preview('workbench')).workbook.sheets[0];
  const drawings=async()=>(await sheet()).drawings;
  const geometry=async()=>JSON.stringify((await drawings()).map(d=>[d.name,d.anchor]));
  const rect=sel=>evaluate(ui(sel)+'.getBoundingClientRect().toJSON()');
  const mouse=(type,point,modifiers=0)=>call('Input.dispatchMouseEvent',{type,x:Math.round(point.x),y:Math.round(point.y),
    button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1,modifiers});
  const drag=async(a,b)=>{
    await mouse('mousePressed',a);await frame();
    for(const k of [.4,.8,1])await mouse('mouseMoved',{x:a.x+(b.x-a.x)*k,y:a.y+(b.y-a.y)*k});
    await frame();await mouse('mouseReleased',b);await frame();
  };
  const extend=async sel=>{
    const p=await ctx.mousePoint(sel);
    for(const type of ['mousePressed','mouseReleased'])await mouse(type,p,process.platform==='darwin'?4:2);
    await frame();
  };
  const focus=async()=>{
    if(!await t.shown(photo+'.office-active-object'))await ctx.hit('select red marker',photo);
    await wait(photo+'.office-active-object');await frame();
  };
  const pair=async()=>{
    await focus();await extend(peer);await wait(peer+'.worksheet-selected-peer');await wait(strip);
  };
  const command=async label=>{
    await click('.document-ribbon [data-office-tab=home]');
    await click(tool('查找与选择'));await click(menu(label));
  };
  const box=async()=>{
    await command('选择对象');await wait(grid+'[data-object-marquee]');
    const left=await rect(photo),right=await rect(peer);
    await drag({x:left.left-8,y:left.top-9},{x:right.right+8,y:right.bottom+9});
    await gone(grid+'[data-object-marquee]');await wait(photo+'.office-active-object');await wait(peer+'.worksheet-selected-peer');
  };
  const buttons=async parent=>evaluate('Array.from('+ui(parent)+'.querySelectorAll("button"),n=>[n.ariaLabel,!n.disabled])');
  await wait(photo+' img');await wait(peer+' img');
  return {...t,command,focus,pair,rect,mouse,drag,box,extend,buttons,sheet,drawings,geometry};
}
export async function checkDrawingSelection(ctx){
  const t=await setup(ctx,'drawing-selection');
  const {command,box,wait,grid,click,gone,rect,evaluate,ui,button,tool,shot,esc,drawings,sheet,roundtrip,status,finish,prove}=t;
  const before=(await status()).revision;
  await command('选择对象');await wait(grid+'[data-object-marquee]');await esc();await gone(grid+'[data-object-marquee]');
  await box();await wait(strip);await shot('two-pictures-box');
  assert.ok(!await t.shown(art(shapeName)+'.worksheet-selected-peer'));
  await command('选择窗格');await wait(pane);
  const dock=await rect(pane),bounds=await rect(grid);
  assert.ok(dock.left>=bounds.right-1);
  const names=await evaluate('Array.from('+ui(pane)+'.querySelectorAll(".worksheet-task-object > button:first-child"),b=>b.ariaLabel)');
  console.log('selection list',JSON.stringify(names));
  for(const name of [shapeName,siblingName,targetName])assert.ok(names.includes(name));
  const action=name=>pane+' '+button(name);
  await click(action('固定窗格'));await wait(pane+'.floating');await click(action('固定窗格'));await gone(pane+'.floating');
  await click(action(shapeName));await wait(art(shapeName)+'.office-active-object');
  await shot('docked-pane');await click(action('关闭任务窗格'));await gone(pane);
  await click(tool('选择窗格'));await wait(pane);
  assert.equal((await status()).revision,before);
  const visible=async()=>(await drawings()).some(d=>d.name===siblingName);
  await click(action('隐藏 '+siblingName));await roundtrip(true,false,visible);
  await wait(action('显示 '+siblingName));await shot('hidden-picture');
  assert.equal((await sheet()).hiddenDrawings.find(d=>d.name===siblingName)?.hidden,true);
  await click(action('显示 '+siblingName));await roundtrip(false,true,visible);
  await click(action('隐藏 '+siblingName));await roundtrip(true,false,visible);
  await prove('U-C62',{box:[targetName,siblingName],skipped:shapeName,before,names});
  await prove('U-L33',{dock,bounds,names,before,after:(await sheet()).hiddenDrawings.map(d=>d.name)});
  await finish(async native=>{
    assert.ok(native.drawings.find(d=>d.name===siblingName)?.hidden);
    assert.equal(await visible(),false);return {hidden:(await sheet()).hiddenDrawings.map(d=>d.name)};
  });
}
export async function checkDrawingPrintable(ctx){
  // Use the same shelf of pictures with the print flags on in this temporary project.
  const path=join(ctx.project,worksheetImageFixture),entries=unzipSync(readFileSync(path));
  const drawing='xl/drawings/survey-images.xml';
  const xml=strFromU8(entries[drawing]);
  assert.equal(xml.split('fPrintsWithSheet="0"').length,3);
  entries[drawing]=strToU8(xml.replaceAll('fPrintsWithSheet="0"','fPrintsWithSheet="1"'));
  const sheet='xl/worksheets/sheet1.xml';
  entries[sheet]=strToU8(strFromU8(entries[sheet]).replaceAll('width="17"','width="10"'));
  writeFileSync(path,zipSync(entries));
  if(ctx.savedChecklistSamples)writeFileSync(join(ctx.savedChecklistSamples,'printing-origin.xlsx'),readFileSync(path));
  return checkDrawingGroups(ctx,true);
}
export async function checkDrawingGroups(ctx,printable=false){
  const t=await setup(ctx,printable?'drawing-printable':'drawing-groups');
  const {pair,click,tool,menu,drawings,wait,evaluate,ui,roundtrip,shot,prove,finish,until,buttons,grid}=t;
  const original=await drawings();
  const kinds=async()=>(await drawings()).map(d=>d.kind).join('|');
  const before=await kinds();
  assert.equal(before,'image|image|shape');
  const checkGroup=async selector=>{
    const g=(await drawings()).find(d=>d.kind==='group');
    assert.deepEqual(g.tree.children.map(n=>[n.name,n.storage]),[[targetName,'pic'],[siblingName,'pic']]);
    assert.ok(g.tree.children[0].resourceId&&g.tree.children[0].resourceId===g.tree.children[1].resourceId);
    const widths=()=>evaluate('Array.from('+ui(selector)+'?.querySelectorAll("img")??[],n=>n.naturalWidth)');
    await until(async()=>{const a=await widths();return a.length===2&&a.every(v=>v>0)},'load both image resources on '+selector);
    return {names:g.tree.children.map(n=>n.name),resource:g.tree.children[0].resourceId,widths:await widths()};
  };
  const combine=async()=>{
    await pair();await click(tool('组合'));await wait(menu('组合所选'));
    const actions=await buttons('[role=menu]');
    console.log('group commands',JSON.stringify(actions));
    assert.deepEqual(actions,[['组合所选',true],['取消组合',false]]);
    await shot('group-selection');await click(menu('组合所选'));
    await roundtrip(before,'group|shape',kinds);
    await wait(group);return checkGroup(group);
  };
  const grouped=await combine();await shot('grouped-pictures');
  await click(group);await click(tool('组合'));await wait(menu('取消组合'));
  assert.deepEqual(await buttons('[role=menu]'),[['组合所选',false],['取消组合',true]]);
  await click(menu('取消组合'));await roundtrip('group|shape',before,kinds);
  const comparison=d=>[d.name,d.id,d.kind,d.anchor];
  const split=await drawings();
  assert.deepEqual(split.map(comparison),original.map(comparison));
  await shot('ungrouped-pictures');
  await combine();
  await click('.office-quick-actions button[aria-label="打印预览"]');
  const paper='.worksheet-print:not([hidden]) .sheet-paper .sheet-drawing-group';
  await wait('.worksheet-print:not([hidden]) .sheet-paper-surface');
  const first=await t.preview('print',{sheet:(await t.sheet()).id,page:1});
  console.log('printed',JSON.stringify({rows:first.rows.map(r=>r.index),cols:first.columns.map(c=>c.index),count:first.count,objects:first.objects?.map(o=>[o.kind,o.name])}));
  assert.equal(!!first.objects?.some(d=>d.kind==='group'),printable);
  assert.ok(first.objects?.some(d=>d.kind==='shape'));
  const restricted=await t.preview('print',{sheet:(await t.sheet()).id,range:'A1:C15',page:1});
  assert.ok(!restricted.objects?.some(d=>d.kind==='group'));
  const printed=printable?await checkGroup(paper):{skipped:'fPrintsWithSheet=0'};
  if(!printable)assert.ok(!await t.shown(paper));
  await shot('grouped-paper');
  await click('.worksheet-view-switches button:first-child');await wait(grid);
  await prove('U-L30',{grouped,split:split.map(comparison),printed});
  await finish(async native=>{
    const active=native.drawings.find(d=>d.kind==='group');
    assert.equal(active.anchorSource.printsWithSheet,printable);
    assert.equal(active.anchorSource.locksWithSheet,false);
    const children=active.tree.children;
    assert.deepEqual(children.map(n=>n.image.relationshipId),['rShared','rShared']);
    assert.ok(children[0].image.resourcePartPath&&children[0].image.resourcePartPath===children[1].image.resourcePartPath);
    return {...await checkGroup(group),printable,relations:children.map(n=>n.image.relationshipId)};
  });
}
export async function checkDrawingAlignment(ctx){
  const t=await setup(ctx,'drawing-alignment');
  const {pair,focus,click,esc,tool,button,wait,gone,geometry,sheet,drawings,buttons,shot,rect,drag,roundtrip,finish,evaluate,ui,prove,until}=t;
  const action=name=>align+' '+button(name);
  const open=async()=>{
    await click(tool('对齐'));await wait(align);return Object.fromEntries(await buttons(align+' .sheet-alignment-actions'));
  };
  const edit=async change=>{
    const before=await geometry();await change();
    await until(async()=>await geometry()!==before,'update drawing anchors');
    const after=await geometry();
    await roundtrip(before,after,geometry);
    return (await drawings()).map(d=>d.anchor);
  };
  const handle=photo+' .worksheet-drawing-handle[data-x=right][data-y=bottom]';
  const resize=async()=>{
    await focus();
    const start=await ctx.mousePoint(handle);
    return edit(()=>drag(start,{x:start.x+32,y:start.y+17}));
  };
  await focus();
  const one=await open();
  assert.equal(await t.text(align+' .muted'),'相对于对象组');
  const six=['左对齐','水平居中','右对齐','顶端对齐','垂直居中','底端对齐'];
  for(const key of [...six,'等宽','等高','等尺寸','横向分布','纵向分布'])assert.equal(one[key],false,key);
  assert.equal(one['对齐网格'],true);assert.equal(one['显示网格'],true);
  await shot('single-alignment');await esc();await gone(align);
  const resized=await resize();
  assert.ok(resized[0].width>145&&resized[0].height>76);assert.equal(resized[1].width,120);
  await pair();
  const handles=await evaluate('Array.from(document.querySelectorAll(".worksheet-drawing:is(.office-active-object,.worksheet-selected-peer)"),n=>({name:n.dataset.drawingName,handles:Array.from(n.querySelectorAll(".worksheet-drawing-handle"),h=>[h.offsetWidth,getComputedStyle(h).borderRadius]),turn:n.querySelector(".worksheet-drawing-rotate")?.offsetHeight}))');
  assert.equal(handles.length,2);
  for(const item of handles){assert.equal(item.handles.length,8);assert.ok(item.handles.every(([w,r])=>w>0&&r==='50%'));assert.ok(item.turn>0)}
  const stripBox=await rect(strip);
  assert.ok(stripBox.bottom<(await rect(photo)).top);
  await shot('two-handles');
  const two=await open();
  for(const key of [...six,'等宽','等高','等尺寸','对齐网格','显示网格'])assert.equal(two[key],true,key);
  for(const key of ['横向分布','纵向分布'])assert.equal(two[key],false,key);
  await shot('two-alignment');
  const sized=await edit(()=>click(action('等尺寸')));
  assert.equal(sized[1].width,sized[0].width);assert.equal(sized[1].height,sized[0].height);
  await pair();
  const start=await ctx.mousePoint(photo);
  const moved=await edit(()=>drag(start,{x:start.x+16,y:start.y+7}));
  const points=async()=>Promise.all([rect(photo),rect(peer)]);
  const bounds=await points();
  assert.ok(bounds[1].x>bounds[0].x);assert.equal(bounds[0].top,bounds[1].top);
  for(const i of [0,1])assert.notDeepEqual(sized[i].from,moved[i].from);
  assert.deepEqual(sized[2],moved[2]);
  await pair();
  const aligned=await edit(()=>click(strip+' '+button('左对齐')));
  assert.equal((await rect(photo)).left,(await rect(peer)).left);
  await prove('U-L28',{resized,sized,moved,stripBox,handles});
  await prove('U-L31',{one,two,aligned});
  await t.history('撤销');await until(async()=>JSON.stringify((await drawings()).map(d=>d.anchor))===JSON.stringify(moved),'restore both drawings before grid snap');await t.painted();
  await pair();await open();
  const snapped=await edit(()=>click(action('对齐网格')));
  for(const item of snapped.slice(0,2)){assert.equal(item.from.rowOffset,0);assert.equal(item.from.columnOffset,0)}
  const lines=async()=>(await sheet()).view?.showGridLines!==false;
  const gridState=await lines();
  await focus();await open();await click(action('显示网格'));await roundtrip(gridState,!gridState,lines);
  await shot('snap-and-grid');await prove('U-L32',{two,sized,snapped,gridState,changed:await lines()});
  await finish(async()=>{
    const fresh=(await drawings()).map(d=>d.anchor);assert.deepEqual(fresh,snapped);
    assert.equal(await lines(),!gridState);
    return {fresh,grid:await lines()};
  });
}
