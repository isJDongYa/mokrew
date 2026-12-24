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
export const zoomFixtures=[file];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const top=name=>'.worksheet-grid-controls button[aria-label="'+name+'"]';
const bar='.sheet-status-tools .zoom-controls:not([hidden]) ';
const field=bar+'input[data-zoom]',slider=bar+'input.worksheet-zoom-slider';
const dialog='dialog.sheet-zoom-dialog:not(.sheet-zoom-warning)[open]',warning='dialog.sheet-zoom-warning[open]';
const option=name=>dialog+' input[type=radio][value="'+name+'"]';
const custom=dialog+' input[type=text]';
const control=(name,parent=dialog)=>parent+' button[aria-label="'+name+'"]';

export async function checkZoom(context){
  try{await exercise(context)}
  catch(error){await context.shot('zoom-failure').catch(()=>{});throw error}
}
async function exercise({openOffice,evaluate,ui,until,mouseClick,hit,activeDocument,host,call,pressEnter,resize,
  shot,savedChecklistSamples,project}){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const read=(s,prop='value')=>evaluate(ui(s)+'?.'+prop);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const closed=s=>until(async()=>!(await visible(s)),'closed '+s);
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const key=async(key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
    await frames();
  };
  const fill=async value=>{
    await tap(custom);
    await evaluate(ui(custom)+'.select()');
    await call('Input.insertText',{text:String(value)});
    await frames();
    assert.equal(await read(custom),String(value));
    assert.ok(await read(option('custom'),'checked'));
  };
  const state=async()=>{
    const {cursor,revision,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {cursor,revision,dirty,sha256:sha(readFileSync(join(project,file)))};
  };
  const current=async n=>{
    await until(async()=>await read(field)===n+'%','active sheet zoom '+n+'%');
    assert.equal(await read(slider),String(n));
    await frames();
  };
  const open=async()=>{await tap(top('显示比例'));await wait(dialog);await frames()};
  const trace={source:file,steps:[]};
  const pic=async(name)=>{
    await frames();
    const metrics=await evaluate(`(()=>[...document.querySelectorAll('dialog.sheet-zoom-dialog[open]')].map(el=>{
      const box=el.getBoundingClientRect();
      return {role:el.getAttribute('role')||'dialog',width:box.width,height:box.height,overflow:el.scrollWidth-el.clientWidth,
        visible:box.top>=0&&box.left>=0&&box.right<=innerWidth+1&&box.bottom<=innerHeight+1};
    }))()`);
    for(const metric of metrics)assert.ok(metric.visible&&metric.overflow<=1,JSON.stringify(metric));
    const data={name,zoom:await read(field),slider:await read(slider),metrics};
    if(await visible(dialog)){
      data.selected=await read(dialog+' input[type=radio]:checked');data.custom=await read(custom);
    }
    await shot('zoom-'+name);
    trace.steps.push(data);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'zoom.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('zoom '+name);
  };
  await resize(1728,1000);
  await openOffice(file,grid);
  if(!await visible(names))await hit('edit review sheet','.document-mode[aria-label="编辑"]');
  await wait(names);await frames();
  await pressEnter(names,'C5');await wait(cell('C5')+'.worksheet-active-cell');
  await hit('view tab','.document-ribbon [data-office-tab="view"]');await wait(top('显示比例'));
  assert.ok(!await visible(top('恰好容纳选定区域')));
  trace.initial=await state();await current(100);await pic('initial');
  await open();
  const labels=await evaluate('[...'+ui(dialog)+'.querySelectorAll("input[type=radio]")].map(s=>s.getAttribute("aria-label"))');
  assert.deepEqual(labels,['200%','100%','75%','50%','25%','恰好容纳选定区域(F)','自定义(C)']);
  trace.options=labels;
  assert.ok(await read(option('100'),'checked'));assert.equal(await read(custom),'100');await pic('dialog');
  await tap(option('75'));await current(100);assert.equal(await read(custom),'75');
  await pic('pending75');await tap(control('取消'));await closed(dialog);await current(100);await pic('cancel');
  await open();await fill(115);await current(100);await pic('custom115');
  await tap(control('确定'));await closed(dialog);await current(115);await pic('apply115');
  await tap(top('100%'));await current(100);await pic('reset');
  await open();await fill(500);await key('Enter',13);await wait(warning);
  assert.match(await read(warning,'textContent'),/10 与 400/u);await current(100);await pic('invalid');
  await tap(control('确定',warning));await closed(warning);
  assert.equal(await read(custom),'500');
  assert.deepEqual(await evaluate('(()=>{const n='+ui(custom)+';return [document.activeElement===n,n.selectionStart,n.selectionEnd]})()'),[true,0,3]);
  await pic('return');await fill(125);await key('Enter',13);await closed(dialog);await current(125);await pic('enter125');
  await tap(top('100%'));await current(100);
  await pressEnter(names,'A3:F21');await wait(cell('A3')+'.worksheet-active-cell');await wait(cell('F21')+'[aria-selected=true]');
  await open();await tap(option('fit'));await current(100);await pic('fitpick');
  assert.equal(await read(custom),'400');
  await tap(control('确定'));await closed(dialog);await frames();
  const ratio=parseInt(await read(field),10);
  assert.ok(ratio>100&&ratio<333);
  await current(ratio);
  await wait(cell('A3')+'.worksheet-active-cell');await wait(cell('F21'));
  assert.equal(await read(names),'A3');
  trace.fit=await evaluate('(()=>{const a='+ui(cell('A3'))+'.getBoundingClientRect(), b='+ui(cell('F21'))+
    '.getBoundingClientRect(),g='+ui(grid)+'.getBoundingClientRect();return {left:a.left-g.left,top:a.top-g.top,right:g.right-b.right,bottom:g.bottom-b.bottom}})()');
  assert.ok(Object.values(trace.fit).every(n=>n>=-1),JSON.stringify(trace.fit));
  await pic('fit');
  trace.anchors=[];
  const anchored=async n=>{
    await wait(cell('A3'));
    const anchor=await evaluate('(()=>{const a='+ui(cell('A3'))+',box=a.getBoundingClientRect(),g='+ui(grid)+
      '.getBoundingClientRect(),corner='+ui(grid+' .worksheet-corner')+'.getBoundingClientRect();'+
      'return {hit:document.elementFromPoint(box.left+box.width/2,box.top+box.height/2)?.closest("td")?.dataset.cell,'+
      'left:box.left-g.left,top:box.top-g.top,gutter:corner.right-g.left,heading:corner.bottom-g.top,width:box.width,height:box.height,text:a.textContent}})()');
    assert.match(anchor.text,/Record/);
    assert.equal(anchor.hit,'A3','the centre of A3 must remain clickable at '+n+'%');
    assert.ok(anchor.gutter>0&&Math.abs(anchor.left-anchor.gutter)<1&&anchor.top>=0&&anchor.top<=anchor.heading+2&&anchor.top+anchor.height>anchor.heading
      &&anchor.width>0&&anchor.height>0,'A3 remains visible at '+n+'% '+JSON.stringify(anchor));
    trace.anchors.push({zoom:n,...anchor});
  };
  for(const n of [200,100,75,50,25]){
    await open();await tap(option(String(n)));assert.equal(await read(custom),String(n));
    await tap(control('确定'));await closed(dialog);await current(n);await anchored(n);
  }
  await open();await fill(9);await tap(control('确定'));await wait(warning);await current(25);
  await key('Escape',27);await closed(warning);await key('Escape',27);await closed(dialog);await current(25);
  for(const n of [10,400]){
    await open();await fill(n);await key('Enter',13);await closed(dialog);await current(n);
    await anchored(n);await pic('bound'+n);
  }
  await open();await tap(option('50'));await tap(control('关闭'));await closed(dialog);await current(400);
  await tap(top('100%'));await current(100);
  await anchored(100);
  trace.presets=[200,100,75,50,25];trace.limits={accepted:[10,400],rejected:[9,500]};
  trace.final=await state();assert.deepEqual(trace.final,trace.initial);await pic('restored');
  console.log('Worksheet zoom passed');
}
