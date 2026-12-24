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
import {book,session} from './check-docx-shape-drawing-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';

export {book};
const paper='.document-body .office-page';
const tab='.document-ribbon:not([hidden]) [data-office-tab="insert"]';
const canvas=paper+' [data-word-canvas]';
const inside=id=>canvas+' [data-word-group-child="'+id+'"]';
const boundsButton='[data-word-group-transform="move"]';
const close=(first,second,eps=.8)=>assert.ok(Math.abs(first-second)<eps,first+' vs '+second);

export async function checkCanvas(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const {d,t,note,draw,list,wait,history,bounds}=await session(c,key);
  // Keep the native page's pointer capture when taking a shot during a drag.
  if(key==='nativeInsertCanvas')await c.call('Emulation.clearDeviceMetricsOverride');
  else await c.resize(1730,995);
  await d.idle();
  const first=await list();
  const state=async()=>{
    const ids=await list(),added=ids.filter(id=>!first.includes(id));
    assert.ok(added.length<2);
    assert.deepEqual(ids.filter(id=>first.includes(id)),first);
    if(!added.length)return null;
    const raw=await draw(added[0]);
    assert.equal(raw.drawingKind,'word-canvas');assert.equal(raw.access,'editable');
    return {id:raw.drawingId,width:raw.width,height:raw.height,x:raw.horizontalOffset,y:raw.verticalOffset,
      members:raw.group.items[0].items.map(({modelId,geometry,x,y,width,height})=>({modelId,geometry,x,y,width,height}))};
  };
  const mouse=async(type,p,count=1)=>{
    await c.call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:count});
    await d.idle();
  };
  const point=(b,x,y)=>({x:b.left+x,y:b.top+y});
  const drag=async(start,end,tag)=>{
    await mouse('mousePressed',start);await mouse('mouseMoved',end);
    await d.observe('.word-text-box-placement');
    await c.shot(tag+'-ghost');await mouse('mouseReleased',end);
  };
  const show=async s=>{
    await d.observe(s);await d.node(s,'n.scrollIntoView({block:"center",behavior:"instant"})');
    await d.idle();return bounds(s);
  };
  const insert=async()=>{
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.tool('插入形状');
  };
  const menu=async s=>{await d.observe(s);await d.node(s,'n.scrollIntoView({block:"nearest",behavior:"instant"})');await d.click(s)};
  let depth=(await d.status()).cursor,current=await state();
  const change=async(tag,act)=>{
    await act();await wait(depth+1);await d.idle();
    const next=await state();note(tag,next);
    assert.notDeepEqual(next,current);await d.observe(canvas);
    await show(canvas);await c.shot(tag+'-done');
    await history('撤销',depth);assert.deepEqual(await state(),current);
    await history('重做',++depth);assert.deepEqual(await state(),next);current=next;
    return next;
  };
  const command=async invoke=>{
    if(invoke)await invoke('图片','插入画布…');
    else{
      await insert();
      await menu('.menu [role=menuitem][aria-label="新建绘图画布"]');
    }
    await d.observe('.document-body[data-word-place-text-box="word.insertCanvas"]');
  };
  const create=async(invoke,rows)=>{
    if(invoke){
      const before=await d.cursor();
      await invoke('图片','dismiss');await d.idle();
      const after=await d.cursor();
      assert.ok(before);assert.deepEqual(after,before);assert.equal(await state(),null);
      assert.ok(rows('图片').every(item=>item.visible&&item.enabled));
      note('dismiss',{before,after});await wait(depth);
    }
    await command(invoke);await d.press('Escape','Escape',27);await wait(depth);assert.equal(await state(),null);
    await command(invoke);
    await d.node(paper,'n.scrollIntoView({block:"start",behavior:"instant"})');await d.idle();
    const pg=await bounds(paper);
    await change('create',()=>drag(point(pg,132,185),point(pg,572,429),'create'));
    close(current.width,330);close(current.height,183);assert.deepEqual(current.members,[]);
  };
  if(key==='nativeInsertCanvas')await runNativeMenu(c,key,create);else await create();
  for(const [name,left,top]of [['rect',27,37],['ellipse',240,105]]){
    await insert();await menu('.menu [data-word-shape-preset="'+name+'"]');
    await d.observe('.document-body[data-word-place-text-box="word.insertShape"]');
    const box=await show(canvas);
    await change(name,()=>drag(point(box,left,top),point(box,left+110,top+78),name));
    const entry=current.members.at(-1);
    assert.equal(entry.geometry,name);await d.observe(inside(entry.modelId));
    close(entry.x/12700,left*.75);close(entry.y/12700,top*.75);
    close(entry.width/12700,82.5);close(entry.height/12700,58.5);
  }
  const pair=current;
  const [a,b]=pair.members;
  assert.equal(pair.members.length,2);
  const locations=async()=>Promise.all([canvas,inside(a.modelId),inside(b.modelId)].map(bounds));
  const clickFrame=async()=>{
    const p=point(await show(canvas),16,12);
    await mouse('mousePressed',p);await mouse('mouseReleased',p);
    await d.observe(boundsButton);
  };
  await clickFrame();const before=await locations();
  await change('move',()=>d.drag(boundsButton,56,28));
  assert.deepEqual(current.members,pair.members);close(current.x-pair.x,42);close(current.y-pair.y,21);
  const after=await locations();note('bounds',{before,after});
  for(const i of [1,2])for(const axis of ['left','top'])close(after[i][axis]-after[0][axis],before[i][axis]-before[0][axis]);
  await clickFrame();const inner=inside(a.modelId);
  const spot=point(await bounds(inner),16,14);
  for(const clickCount of [1,2]){
    await mouse('mousePressed',spot,clickCount);await mouse('mouseReleased',spot,clickCount);
  }
  await d.observe(inner+'[data-word-child-selected]');await c.shot('selected-member');
  await change('only-first',()=>d.press('ArrowRight','ArrowRight',39,8));
  assert.deepEqual(current.members[1],b);
  close((current.members[0].x-a.x)/12700,7.5);assert.equal(current.members[0].y,a.y);
  await clickFrame();await d.press('Escape','Escape',27);await d.idle();
  const back=await d.cursor();note('exit',{back});assert.ok(back?.id);
  assert.equal(await d.node(canvas,'!n.hasAttribute("data-word-group-selected")'),true);
  await t.pages('live');await t.reopen();await t.pages('cold');
  assert.deepEqual(await state(),current);
  await show(canvas);await c.shot('reopened');
  await d.click('button.document-mode[aria-label="编辑"]');await show(canvas);
  await d.observe(inside(a.modelId));await d.observe(inside(b.modelId));
  c.passed(...(key==='nativeInsertCanvas'?['UI-N072','UI-N197']:['UI-I074']));
}
