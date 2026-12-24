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
import {unzipSync} from 'fflate';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {book,session} from './check-docx-shape-drawing-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {mixedPictures} from './check-docx-picture-batch-desktop.mjs';
export {book};
const menu=label=>'.menu [role^=menuitem][aria-label="'+label+'"]';
const dialog='dialog.word-picture-batch[open]';
const compare='dialog.word-picture-compare[open]';
const selected=id=>'.document-body .office-page [data-word-picture="'+id+'"]';
const item=id=>dialog+' [data-source="'+id+'"]';
const apply=dialog+' [aria-label="应用"]';
const source='word/media/image1.png';
const sample=async buffer=>{
  const image=await loadImage(buffer);
  const canvas=createCanvas(image.width,image.height),g=canvas.getContext('2d');g.drawImage(image,0,0);
  return {w:image.width,h:image.height,points:[[1,1],[460,190],[250,190],[300,190],[240,190]]
    .map(([x,y])=>[...g.getImageData(x,y,1,1).data])};
};

export async function checkRetouch(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,mode=key.slice(7);
  const name=book[0],file=join(c.project,name);
  await mixedPictures(c,name,key);
  const sketch=createCanvas(920,380),g=sketch.getContext('2d');
  g.fillStyle='#ffffff';g.fillRect(0,0,920,380);
  if(mode==='Lines'){
    g.translate(460,190);g.rotate(Math.PI/20);
    g.fillStyle='#243859';
    for(let y=-128;y<150;y+=32)g.fillRect(-316,y,632,9);
  }else{
    g.fillStyle='#7395b3';g.fillRect(250,55,420,270);
    g.fillStyle='#ffffff';g.fillRect(400,130,120,120);
  }
  probe(c,name).prepare((xml,parts)=>{
    parts[source]=sketch.encodeSync('png');
    return mode==='Key'?xml.replace('<a:xfrm>','<a:xfrm rot="900000" flipH="1">'):xml;
  });
  const initial=readFileSync(file),parts=unzipSync(initial);
  const {d,t,draw,list,note,wait,history}=await session(c,key);
  const state=async()=>Promise.all((await list()).map(draw));
  const original=await state(),depth=(await d.status()).cursor;
  note('initial',{original,reference:await sample(parts[source])});
  const unchanged=async()=>{
    await wait(depth);assert.deepEqual(await state(),original);assert.deepEqual(readFileSync(file),initial);
  };
  const escape=()=>d.press('Escape','Escape',27);
  const start=async tag=>{
    await d.selected();
    if(mode==='Key'){
      await d.tool('图片颜色');await d.click(menu('设置透明色'));
      const frame=selected(1)+'[data-word-pick-transparent]';
      await d.observe(frame);
      const at=await c.mousePoint(frame+' .word-picture-surface');
      await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
      await c.until(()=>d.node('.word-color-sample','n?.textContent==="#FFFFFF"'),'white at rotated crop center');
      const cursor=await d.node(frame+' .word-picture-surface','getComputedStyle(n).cursor');
      assert.equal(cursor,'crosshair');note(tag,{cursor,at,color:'#FFFFFF'});await c.shot(key+'-'+tag);
      if(tag==='cancel')await escape();
      else if(tag==='switch')await d.click(selected(2));
      else for(const type of ['mousePressed','mouseReleased'])
        await c.call('Input.dispatchMouseEvent',{...at,type,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
      await c.until(()=>d.node(frame,'!n'),'leave image sampler');
      if(tag==='switch')await d.observe(selected(2)+'[data-selected]');
      return;
    }
    if(mode==='Edge'||mode==='Sharp')await d.tool(mode==='Edge'?'移除背景':'锐化');
    else{
      await d.tool('批量处理图片');await d.click(menu(mode==='Many'?'批量移除背景':'矫正'));
    }
    await d.observe(dialog+' .word-batch-list[aria-busy=false]');
    if(mode==='Many'){
      assert.match(await d.node(item(3),'n.innerText'),/无法分离背景/u);
      await d.observe(apply+':disabled');await c.shot(key+'-unsupported-'+tag);
      await d.click(item(3)+' input[type=checkbox]');
    }
    if(mode==='Lines')await d.change(dialog+' [aria-label="范围"]','current');
    await d.observe(apply+':enabled');
    const text=await d.node(item(1)+' span','n.textContent');
    note(tag,{text});await c.shot(key+'-'+tag);
    if(mode==='Lines')near(Number.parseFloat(text.split(' · ')[1]),-9);
    await d.click(item(1)+' .word-batch-compare');
    await d.observe(compare);
    await c.until(()=>d.node(compare,'[...n.querySelectorAll("img")].every(i=>i.complete&&i.naturalWidth===920)'),'before and after images');
    await d.click(compare+' input[type=checkbox]');
    await d.observe(compare+' [data-original-size]');await c.shot(key+'-actual-'+tag);
    await escape();await c.until(()=>d.node(compare,'!n'),'close comparison');
    if(tag==='cancel')await escape();else await d.click(apply+':enabled');
    await c.until(()=>d.node(dialog,'!n'),'close processing dialog');
  };
  await start('cancel');await unchanged();
  if(mode==='Key'){await start('switch');await unchanged()}
  await start('apply');await wait(depth+1);await d.idle();
  const after=await state();note('applied',{after});
  assert.notDeepEqual(after,original);
  assert.deepEqual(after[2],original[2]);
  if(mode==='Many')assert.equal(after[0].resourceId,after[1].resourceId);
  else assert.deepEqual(after[1],original[1]);
  for(const prop of ['crop','placement','horizontalOffset','verticalOffset','width','height','rotation','flipH','anchorParagraphId'])
    assert.deepEqual(after[0][prop],original[0][prop],prop);
  await history('撤销',depth);assert.deepEqual(await state(),original);
  await history('重做',depth+1);assert.deepEqual(await state(),after);
  await t.reopen();assert.deepEqual(await state(),after);
  const archive=unzipSync(readFileSync(file)),payload=archive[after[0].resourceId];
  assert.notDeepEqual(payload,parts[source]);
  if(mode!=='Many')assert.deepEqual(archive[source],parts[source]);
  const pixels=await sample(payload);note('reopened',{after,pixels});
  writeFileSync(join(c.savedChecklistSamples,'processed.png'),payload);
  assert.deepEqual([pixels.w,pixels.h],[920,380]);
  const [corner,hole,edge,solid,outside]=pixels.points;
  if(mode==='Lines')assert.equal(corner[3],0);
  else{
    assert.deepEqual(solid,[115,149,179,255]);
    if(mode==='Sharp'){
      assert.equal(corner[3],255);assert.ok(edge[0]<solid[0]);assert.deepEqual(hole,[255,255,255,255]);
    }else{
      assert.equal(corner[3],0);assert.equal(outside[3],0);
      assert.equal(hole[3],mode==='Key'?0:255);assert.deepEqual(edge,solid);
    }
  }
  await c.shot(key+'-reopened');c.passed(key);
}
function near(angle,target){assert.ok(Math.abs(angle-target)<.4,String(angle))}
