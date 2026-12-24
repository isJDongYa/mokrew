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
import { hash } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action} from './check-pdf-core-metrics-desktop.mjs';
import {key} from './check-pdf-local-desktop.mjs';

const file='pdf-09-page-organization.pdf';
export const readerStateFixtures=[file];
export async function checkReaderState(ctx){
  const {ui,host,project,evaluate,until,hit,valueOf,openOffice,shot,call,activeDocument,savedChecklistSamples:out}=ctx;
  await openOffice(file,'canvas.pdf-page');
  const id=await activeDocument(),input=readFileSync(join(project,file));
  const status=()=>host.runtime.dispatch('document.status',{id});
  const initial=await status();
  const read='.document-reading-controls:not([hidden]) ',viewport='.document-body.pdf-document';
  const meter=read+'input[data-zoom]',field=read+'input[type=number]';
  const control=name=>read+action(name);
  const scale=async n=>{
    await valueOf(meter,String(n));
    await until(()=>evaluate(ui(meter)+'.value==="'+n+'%"'),'zoom to '+n);
  };
  const goto=async n=>{
    await valueOf(field,String(n));
    await until(()=>evaluate(ui(field)+'.value==="'+n+'" && !!'+ui('.pdf-stage[data-page="'+n+'"] canvas.pdf-page')+'?.width'),'locate page '+n);
  };
  const settle=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const state=()=>evaluate(`(()=>{
    const v=${ui(viewport)},page=Number(${ui(field)}.value),box=v.getBoundingClientRect();
    const paper=v.querySelector('.pdf-stage[data-page="'+page+'"]').getBoundingClientRect();
    return {page,zoom:parseFloat(${ui(meter)}.value),top:v.scrollTop,left:v.scrollLeft,
      x:box.x+box.width/2,y:box.y+box.height/2,offset:paper.top-box.top,tool:v.dataset.pdfPan??'text'};
  })()`);
  const wheel=(x,y,deltaY,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mouseWheel',x,y,deltaY,deltaX:0,modifiers});
  if(!await evaluate(ui(control('连续滚动'))+'.getAttribute("aria-pressed")==="true"'))await hit('read across pages',control('连续滚动'));
  await scale(125);
  await goto(3);
  await settle();
  const show=await state();
  await hit('play E from the third page',control('全屏放映'));
  await until(()=>evaluate('!!document.querySelector(\'.pdf-presentation:fullscreen .pdf-presentation-page[data-page="3"] canvas\')'),'play from physical page 3');
  await shot('pdf-reader-slide-three');
  await key(ctx,'Escape',27);
  await until(async()=>{
    const restored=await state();
    return restored.page===3&&restored.zoom===show.zoom&&restored.tool===show.tool&&Math.abs(restored.top-show.top)<3
      &&Math.abs(restored.left-show.left)<3&&await evaluate('!document.fullscreenElement');
  },'restore the same page and cursor mode');
  const returned=await state();
  const height=await evaluate(ui('.pdf-stage[data-page="3"]')+'.getBoundingClientRect().height');
  await wheel(returned.x,returned.y,Math.ceil(height+212));
  const across=await until(async()=>{const v=await state();return v.page>3&&v.offset<-20&&v},'scroll to an offset inside the next page').catch(async e=>{throw new Error(e.message+JSON.stringify([show,await state()]))});
  await evaluate('new Promise(done=>setTimeout(()=>done(true),700))');
  const stopped=await state();
  assert.ok(Math.abs(stopped.top-across.top)<2 && stopped.offset<-20);
  await shot('pdf-reader-scroll-fragment');
  await scale(38);
  for(const n of [28,25,25]){
    const at=await evaluate(`(()=>{
      const b=${ui(meter)}.previousElementSibling.getBoundingClientRect();return {x:b.x+b.width/2,y:b.y+b.height/2};
    })()`);
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...at,buttons:type==='mousePressed'?1:0,button:'left',clickCount:1});
    await until(async()=> (await state()).zoom===n,'minimum '+n);
  }
  assert.ok(await evaluate(ui(meter)+'.previousElementSibling.disabled'));
  assert.match(await evaluate(ui(meter)+'.getAttribute("aria-description")'),/25%/);
  await goto(2);
  const minimum=await state();
  await shot('pdf-reader-minimum');
  await scale(250);
  await goto(3);
  const point=await until(()=>evaluate(`(()=>{
    const p=document.querySelector('.pdf-stage[data-page="3"]');
    const item=[...p.querySelectorAll('.pdf-text span')].find(e=>e.textContent.includes('prefix'));
    if(!item?.firstChild)return;
    item.scrollIntoView({block:'center',inline:'center'});
    const r=document.createRange();r.selectNodeContents(item);
    const s=getSelection();s.removeAllRanges();s.addRange(r);
    const b=p.getBoundingClientRect(),v=${ui(viewport)}.getBoundingClientRect(),box=r.getBoundingClientRect();
    const x=Math.min(v.right-25,Math.max(v.left+25,box.left+box.width/2)),y=box.top+box.height/2;
    if(!p.contains(document.elementFromPoint(x,y)))return;
    return {x,y,fx:(x-b.left)/b.width,fy:(y-b.top)/b.height,text:s.toString()};
  })()`),'pointer beside selected text');
  await settle();
  await wheel(point.x,point.y,-40,2);
  await until(async()=> (await state()).zoom>250,'modified wheel');
  await settle();
  const magnified=await state();
  const box=await evaluate(ui('.pdf-stage[data-page="3"]')+'.getBoundingClientRect().toJSON()');
  const error=Math.hypot(box.x+box.width*point.fx-point.x,box.y+box.height*point.fy-point.y);
  assert.ok(error<1.1,JSON.stringify({error,point,box}));
  assert.ok(Math.abs(magnified.zoom-250*Math.exp(.08))<.02);
  await shot('pdf-reader-selected-point');
  assert.deepEqual(await status(),initial);
  assert.deepEqual(readFileSync(join(project,file)),input);
  writeFileSync(join(out,'reader-state.json'),JSON.stringify({file,source:hash(input),show,returned,across,stopped,minimum,point,magnified,error},null,2));
}
