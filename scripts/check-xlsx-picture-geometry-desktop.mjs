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
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
import {targetName,siblingName,shapeName,worksheetImageFixture} from './check-xlsx-worksheet-images.mjs';
export const pictureGeometryFixtures=[worksheetImageFixture];
const art=t=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(t)+']';
const tab=title=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(title)+']';
async function setup(ctx,report) {
  const action=await homeTools(ctx,report,worksheetImageFixture);
  const drawings=async()=>(await action.preview('workbench')).workbook.sheets[0].drawings;
  const current=async(name=targetName)=>(await drawings()).find(d=>d.name===name);
  const focus=async(name=targetName)=>{
    const shape=name===shapeName;
    await action.wait(art(name));
    if(!await action.shown(art(name)+'.office-active-object'))await ctx.hit('select '+name,art(name));
    await action.wait(art(name)+'.office-active-object');
    const panel=tab(shape?'绘图工具':'图片工具');
    if(!await action.shown(panel+'[aria-selected=true]'))await action.click(panel);
    await action.frame();await action.frame();
  };
  const before=await drawings();
  return {...action,focus,drawings,current,before};
}

export async function checkPictureGeometry(ctx){
  const {focus,current,click,tool,menu,ui,wait,evaluate,shot,prove,roundtrip,finish,drawings,before,value,until,enter,type}=await setup(ctx,'picture-geometry');
  await focus();
  const lock='.sheet-ribbon input[aria-label="锁定纵横比"]';
  const input=n=>'.sheet-ribbon .sheet-object-size input[aria-label="'+n+'"]';
  const dims=async()=>[await value(input('宽度')),await value(input('高度'))];
  const anchor=async()=>JSON.stringify((await current()).anchor);
  const original=await dims();assert.deepEqual(original,['3.18','1.69']);
  const base=await anchor();
  await click(lock);
  assert.ok(await evaluate(ui(lock)+'.checked'));
  await click(input('宽度'));await type('4.8');await enter();
  await until(async()=>await anchor()!==base,'resize to centimeters');
  const resized=await anchor(),res=JSON.parse(resized);
  assert.ok(Math.abs(res.width/res.height-120/64)<.001);
  await roundtrip(base,resized,anchor);
  await focus();assert.ok(await evaluate(ui(lock)+'.checked'));await shot('picture-size-locked');
  const measured=await dims();assert.deepEqual(measured,['4.8','2.56']);
  await click(tool('重设大小'));await roundtrip(resized,base,anchor);
  await prove('U-L18',{original,base,resized,measured});
  await focus();await click(tool('旋转'));
  const labels=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),n=>n.getAttribute("aria-label"))');
  assert.deepEqual(labels.slice(0,4),['向左旋转 90°','向右旋转 90°','水平翻转','垂直翻转']);
  await click(menu(labels[0]));
  const angle=async()=>(await current()).rotation??0;
  await roundtrip(0,270,angle);
  await focus();await click(tool('旋转'));await click(menu(labels[1]));await roundtrip(270,0,angle);
  for(const [index,attr] of [[2,'flipX'],[3,'flipY']]){
    const flipped=async()=>Boolean((await current()).tree.transform?.[attr]);
    await focus();await click(tool('旋转'));await click(menu(labels[index]));await roundtrip(false,true,flipped);
    await until(()=>evaluate(ui(art(targetName)+' img')+'.style.transform.includes("scale(")'),'visible '+attr);
  }
  const z=async()=>(await drawings()).map(s=>s.name).join(',');
  const initial=await z(),layers=[];
  for(const [menuName,entry] of [['上移一层','上移一层'],['上移一层','置于顶层'],['下移一层','下移一层'],['下移一层','置于底层']]){
    const prior=await z();
    await focus();await click(tool(menuName));await click(menu(entry));await until(async()=>await z()!==prior,entry);
    const next=await z();await roundtrip(prior,next,z);layers.push(next);
  }
  assert.equal(await z(),initial);assert.equal(layers[1].split(',').at(-1),targetName);
  await prove('U-L29',{labels,layers});
  await finish(async native=>{
    const [first]=native.drawings;
    assert.equal(first.name,targetName);assert.equal(first.tree.transform.flipX,true);assert.equal(first.tree.transform.flipY,true);
    assert.deepEqual(first.anchor,before[0].anchor);assert.deepEqual((await drawings()).slice(1),before.slice(1));
    return {anchor:first.anchor,transform:first.tree.transform,order:await z()};
  });
}

export async function checkPictureCrop(ctx){
  const {focus,current,click,tool,wait,ui,until,evaluate,shot,prove,roundtrip,finish,drawings,before,button,read,status,esc}=await setup(ctx,'picture-crop');
  const panel='.sheet-picture-crops';
  const gallery=async()=>{await focus();await click(tool('裁剪选项'));await wait(panel)};
  const shape=async()=>(await current()).tree.shape;
  const preview=art(targetName)+' [data-crop-shape=ellipse]';
  const cells=await read();
  const rev=(await status()).revision;
  await gallery();
  const options=await evaluate('Array.from(document.querySelectorAll(".sheet-crop-choices > strong"),n=>n.textContent)');
  assert.equal(options[0],'矩形');assert.ok(options.includes('基本形状'));
  await shot('crop-shapes');await esc();assert.equal((await status()).revision,rev);
  await gallery();await click(panel+' [data-preset=ellipse]');await roundtrip('rect','ellipse',shape);
  await wait(preview);
  const hits=await evaluate(`(()=>{const r=${ui(preview)}.getBoundingClientRect();
    return [.07,.5,.93].map(n=>!!document.elementFromPoint(r.x+n*r.width,r.y+n*r.height).closest('[data-drawing-id]'))})()`);
  assert.deepEqual(hits,[false,true,false]);
  await gallery();await click(panel+' '+button('按比例裁剪'));
  console.log('ratio options',await evaluate(ui(panel)+'?.innerText'));await wait(panel+' '+button('1:1'));await shot('crop-ratios');
  const cropped=async()=>JSON.stringify((await current()).crop??null);
  await click(panel+' '+button('1:1'));await until(async()=>await cropped()!=='null','applied ratio');
  const ratio=await cropped();await roundtrip('null',ratio,cropped);
  const square=await current();assert.equal(square.anchor.width,square.anchor.height);
  assert.deepEqual([square.crop.left,square.crop.right],[.23333,.23333]);
  await gallery();await click(panel+' '+button('重置裁剪'));await roundtrip(ratio,'null',cropped);
  assert.equal(await shape(),'rect');
  await gallery();await click(panel+' [data-preset=ellipse]');await roundtrip('rect','ellipse',shape);
  await prove('U-L17',{options,hits,ratio,square:square.anchor});
  const points=async()=>JSON.stringify((await current(shapeName)).tree.custom?.paths[0].points.map(p=>[p.x,p.y])??null);
  const coords=[[0,0],[100,0],[80,100],[10,100]];
  await focus(shapeName);await click(tool('编辑顶点'));await wait('.form-popover textarea');
  await ctx.valueOf('.form-popover textarea',coords.map(x=>x.join(',')).join('\n'));
  await click('.form-popover button[type=submit]');await roundtrip('null',JSON.stringify(coords),points);
  await focus();await click(tool('删除对象'));const count=async()=>(await drawings()).length;
  await roundtrip(3,2,count);
  assert.equal(await current(),undefined);assert.deepEqual(await current(siblingName),before[1]);
  assert.deepEqual(await read(),cells);
  await ctx.hit('restore deleted image','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=>await count()===3,'restore picture');
  assert.deepEqual(await current(siblingName),before[1]);
  await prove('X22',{coords,unchanged:siblingName});
  await finish(async native=>{
    assert.equal(native.drawings[0].tree.shape,'ellipse');
    assert.equal(await points(),JSON.stringify(coords));
    assert.deepEqual(await current(siblingName),before[1]);assert.deepEqual(await read(),cells);
    await wait(preview);await shot('crop-reopened');
    return {shape:await shape(),points:coords,sibling:before[1].name};
  });
}
