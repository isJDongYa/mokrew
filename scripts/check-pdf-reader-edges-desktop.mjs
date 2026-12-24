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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';

const fixture='pdf-01-operations-report.pdf';
export const pdfEdgeFixtures=[fixture];
export async function checkPdfReaderEdges(ctx) {
  const {openOffice,activeDocument,host,evaluate,hit,valueOf,ui,until,project,call,shot}=ctx;
  await openOffice(fixture,'.pdf-stage[data-page="1"] canvas.pdf-page');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const original=readFileSync(join(project,fixture));
  const before=await status();
  await hit('continuous reading','.document-reading-controls button[aria-label="连续查看"]');
  await valueOf('.document-reading-controls input[data-zoom]','400');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="400%"'),'zoom to reach both corners');
  const pointer=async(point,button,clickCount)=>{
    for(const type of ['mousePressed','mouseReleased']){
      await call('Input.dispatchMouseEvent',{type,x:point.x,y:point.y,button,clickCount,
        buttons:type==='mousePressed' ? (button==='right'?2:1):0});
    }
  };
  const word=async right=>{
    const position=await until(()=>evaluate(`(() => {
      const view=${ui('.pdf-document')},v=view.getBoundingClientRect();
      const run=[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')].find(s=>s.textContent.startsWith('Record NB'));
      if(!run?.firstChild)return;
      const r=document.createRange(),n=run.textContent.indexOf(${JSON.stringify(right?'series':'Record')});
      if(n<0)return;
      r.setStart(run.firstChild,n);r.setEnd(run.firstChild,n+6);
      const current=r.getBoundingClientRect(),right=${right};
      if(getComputedStyle(view).scrollBehavior!=='auto')view.scrollTo({top:view.scrollTop,left:view.scrollLeft,behavior:'instant'});
      view.scrollBy({left:right?current.right-v.right+25:current.left-v.left-25,
        top:right?current.top-v.top-180:current.bottom-v.bottom+26,behavior:'instant'});
      const next=r.getBoundingClientRect(),x=next.left+next.width/2,y=next.top+next.height/2;
      if(run.contains(document.elementFromPoint(x,y)))return {x,y,v:v.toJSON(),next:next.toJSON()};
    })()`),'place selected glyphs against the '+(right?'right edge':'lower left'));
    console.log('word placement',position);
    if(right)assert.ok(Math.abs(position.next.right-position.v.right)<33);
    else assert.ok(Math.abs(position.next.left-position.v.left)<33 && Math.abs(position.next.bottom-position.v.bottom)<33);
    await pointer(position,'left',1);
    await pointer(position,'left',2);
    await until(()=>evaluate('getSelection()?.toString()==='+JSON.stringify(right?'series':'Record')),'select exact word');
    return position;
  };
  const selected=await word(true);
  const tools='.pdf-reading-selection-tools';
  const box=await until(()=>evaluate(ui(tools)+'?.getBoundingClientRect().toJSON()'),'place the floating selection tools');
  const {v,next}=selected;
  console.log('right-edge tools',box);
  assert.ok(box.left>=v.left && box.right<=v.right && box.top>=v.top && box.bottom<=v.bottom);
  assert.ok(box.bottom<=next.top||box.top>=next.bottom||box.right<=next.left||box.left>=next.right);
  await shot('pdf-word-right-edge');
  const lower=await word(false);
  await pointer(lower,'right',1);
  const last='.menu [role=menuitem][aria-label="给所选文字加波浪线"]';
  const menu=await until(()=>evaluate(`(()=>{
    const b=${ui(last)}?.getBoundingClientRect();
    if(b)return {rect:b.toJSON(),height:innerHeight,width:innerWidth,
      reachable:${ui(last)}.contains(document.elementFromPoint(b.left+b.width/2,b.bottom-3))};
  })()`),'open the full menu at bottom left');
  console.log('last contextual item',menu);
  assert.ok(menu.reachable && menu.rect.left>=0 && menu.rect.bottom<=menu.height && menu.rect.right<=menu.width);
  await shot('pdf-lower-left-context');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(last)),'dismiss the context menu');
  assert.equal(await evaluate('getSelection()?.toString()'),'Record');
  await shot('pdf-lower-left-restored');
  assert.equal((await status()).cursor,before.cursor);
  assert.deepEqual(readFileSync(join(project,fixture)),original);
}
