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
import {unzipSync} from 'fflate';
import {loadImage,createCanvas} from '@napi-rs/canvas';
import {vectorIconFixtures} from './check-docx-vector-icons-desktop.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';

export {vectorIconFixtures};
const [legend,signal]=vectorIconFixtures;
const frame=id=>'.document-body .office-page [data-word-picture="'+id+'"]';
const tab='.document-ribbon:not([hidden]) [data-office-tab=insert]';
const item=name=>'.menu [role=menuitem][aria-label="'+name+'"]';
const theme='.form-popover select[aria-label="主题色"]';

async function open(c,key){
  const {d,t,note,draw,list,wait,history}=await session(c,key,legend);
  const state=async()=>Promise.all((await list()).map(draw));
  const change=async(label,run)=>{
    const before=await state(),depth=(await d.status()).cursor;
    await run();await wait(depth+1);await d.idle();
    const after=await state();
    assert.notDeepEqual(after,before);note(label,{after});await c.shot(key+'-'+label);
    await history('撤销',depth);assert.deepEqual(await state(),before);
    await history('重做',depth+1);assert.deepEqual(await state(),after);
    return after;
  };
  const insert=async(label,builtin=false)=>{
    const before=await list();
    const after=await change(label,async()=>{
      if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
      await d.tool('矢量图标');
      const gauge=item('仪表')+' img';await d.observe(gauge);
      if(builtin){
        const gallery=await c.until(()=>d.node(gauge,'(()=>{const icons=[...n.closest(".menu").querySelectorAll("img")];'+
          'return icons.every(im=>im.complete&&im.naturalWidth===24)&&icons.map(im=>im.closest("button").ariaLabel)})()'),'gallery art');
        assert.deepEqual(gallery,['勾选','警告','位置','日历','仪表','相机','安全','文档']);
        for(const name of ['状态','行程','设备','办公'])await d.observe(item(name)+':disabled');
        note('gallery',{gallery});await c.shot('local-icon-gallery');
        await d.click(item('仪表'));
      }else{
        await d.click(item('从 SVG 文件插入'));await d.pick(signal);
      }
    });
    assert.equal(after.length,before.length+1);
    const added=after.find(icon=>!before.includes(icon.id));
    assert.deepEqual([added.width,added.height],builtin?[42,42]:[96,60]);
    return added;
  };
  const color=async(id,slot,hex)=>{
    await d.selected(id);await d.tool('图标颜色');await d.observe(theme);
    await d.change(theme,slot);
    if(slot==='custom')await d.change('.form-popover input[type=color]',hex);
    await c.shot(key+'-color');
    return change('tint',()=>d.click('.form-popover button[type=submit]'));
  };
  const paint=async(id,label,sourceWidth)=>{
    const selector=frame(id);
    await d.observe(selector);
    await d.node(selector,'n.scrollIntoView({block:"center",inline:"center",behavior:"instant"})');await d.idle();
    const image=await c.until(()=>d.node(selector,'(()=>{const list=[...n.querySelectorAll("img")].filter(im=>im.getClientRects().length),'+
      'im=list[0];return im?.complete&&im.naturalWidth&&{images:list.length,source:im.currentSrc.slice(0,26),'+
      'width:im.naturalWidth,height:im.naturalHeight,rect:im.getBoundingClientRect().toJSON()}})()'),'vector art');
    note(label,{image});assert.equal(image.images,1);assert.equal(image.width,sourceWidth);
    assert.match(image.source,/^(?:data:image\/svg\+xml;base64,|blob:)/u);
    return image;
  };
  const reopen=async()=>{
    const prior=await state();await t.pages('before-save');await t.reopen();
    const cold=await state();assert.deepEqual(cold,prior);await t.pages('after-reopen');
    note('reopened',{cold});await c.shot(key+'-reopened');
    const mode='button.document-mode[aria-label="编辑"]';
    if(await d.node(mode,'!!n'))await d.click(mode);
    await d.idle();
    const files=unzipSync(readFileSync(join(c.project,legend)));
    const assets=icon=>({svg:Buffer.from(files[icon.vectorResourceId]),png:Buffer.from(files[icon.fallbackResourceId])});
    return {cold,assets};
  };
  return {d,t,note,change,insert,color,paint,reopen,draw};
}

async function pixels(bytes,hex){
  const image=await loadImage(bytes),ctx=createCanvas(image.width,image.height).getContext('2d');
  ctx.drawImage(image,0,0);
  const data=ctx.getImageData(0,0,image.width,image.height).data;
  const rgb=Buffer.from(hex.slice(1),'hex');let count=0;
  for(let i=0;i<data.length;i+=4)if(data[i]===rgb[0]&&data[i+1]===rgb[1]&&data[i+2]===rgb[2]&&data[i+3]===255)count++;
  return count;
}

export async function iconTheme(c){
  const {d,t,note,insert,color,paint,reopen,draw}=await open(c,'icon-theme');
  const icon=await insert('gauge',true);
  const slot='accent2',hex='#'+(await t.read({scope:'overview'})).themePalette.palette[slot];
  await paint(icon.id,'gauge-paint',24);
  const [tinted]=await color(icon.id,slot,hex);
  assert.deepEqual(tinted.pictureSources.vectorTheme,{name:slot,color:hex});
  const {assets}=await reopen();
  await paint(icon.id,'gauge-reopened',24);
  await d.selected(icon.id);await d.tool('图标颜色');await d.observe(theme);
  assert.equal(await d.node(theme,'n.value'),slot);
  await c.shot('gauge-theme-reopened');
  const {svg,png}=assets(await draw(icon.id));
  assert.ok(svg.toString().includes(hex));assert.deepEqual([png.readUInt32BE(16),png.readUInt32BE(20)],[48,48]);
  const fill=await pixels(png,hex);assert.ok(fill>80);
  note('gauge-media',{fill,slot,hex,svg:svg.toString()});
  c.passed('UI-T133 native themed icon');
}

export async function sharedIcons(c){
  const {d,t,note,change,insert,color,paint,reopen,draw}=await open(c,'icon-pair');
  const a=await insert('first'),b=await insert('second');
  assert.notEqual(a.id,b.id);
  for(const key of ['vectorResourceId','fallbackResourceId'])assert.equal(a[key],b[key]);
  await change('place',()=>t.edit({kind:'document.batch',commands:[a,b].map(({id},i)=>({
    kind:'word.setImageProperties',drawingId:id,placement:'floating',horizontalRelativeFrom:'page',
    verticalRelativeFrom:'page',horizontalOffset:100+i*160,verticalOffset:250,wrap:'none'}))}));
  const second=await draw(b.id),hex='#c34465';
  await color(a.id,'custom',hex);
  assert.deepEqual(await draw(b.id),second);
  const first=await draw(a.id);
  for(const key of ['vectorResourceId','fallbackResourceId'])assert.notEqual(first[key],second[key]);
  await d.selected(b.id);
  await change('move',()=>d.drag(frame(b.id),44,32));
  const moved=await draw(b.id);
  assert.notDeepEqual(moved.anchor,second.anchor);
  assert.deepEqual(await draw(a.id),first);
  assert.equal(moved.vectorResourceId,second.vectorResourceId);
  await c.valueOf('.word-zoom-controls input[data-zoom]','200%');await d.idle();
  for(const id of [a.id,b.id]){
    const im=await paint(id,'zoom-'+id,160);
    assert.ok(Math.abs(im.rect.width-256)<1);
  }
  await c.shot('dual-icons-zoom');
  const body='.document-body .office-page p[data-word-paper-text]';
  const target=await d.node(body,'Array.from(document.querySelectorAll('+JSON.stringify(body)+')).find(p=>p.textContent.trim().length>4)?.dataset.paragraph');
  await d.clickGlyph(body+'[data-paragraph="'+target+'"]',1);await d.idle();
  const caret=await d.node(body,'getSelection().anchorNode?.parentElement.closest("[data-paragraph]")?.dataset.paragraph');
  assert.equal(caret,target);note('body-caret',{caret});
  const {assets}=await reopen();
  const x=assets(first),y=assets(moved);
  assert.deepEqual(y.svg,readFileSync(join(c.project,signal)));
  assert.ok(x.svg.toString().includes(hex));assert.notDeepEqual(x.png,y.png);
  const changed=await pixels(x.png,hex),unchanged=await pixels(y.png,hex);
  assert.ok(changed>30000);assert.equal(unchanged,0);
  note('fallback-pixels',{changed,unchanged,hex});
  for(const id of [a.id,b.id])await paint(id,'reopened-'+id,160);
  c.passed('UI-J060 independent shared icon tint and placement');
}
