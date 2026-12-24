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
import {createHash} from 'node:crypto';
import {unzipSync} from 'fflate';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
import {targetName,siblingName,worksheetImageFixture} from './check-xlsx-worksheet-images.mjs';
export const pictureStylesFixtures=[worksheetImageFixture];

export async function checkPictureStyles(ctx) {
  const {status,preview,call,ui,shot,evaluate,wait,click,gone,until,menu,button,tool,roundtrip,finish,prove,esc,shown}=await homeTools(ctx,'picture-styles',worksheetImageFixture);
  const partHashes=()=>Object.fromEntries(Object.entries(unzipSync(readFileSync(join(ctx.project,worksheetImageFixture))))
    .filter(([k])=>k.startsWith('xl/media/')).map(([k,bytes])=>[k,createHash('sha256').update(bytes).digest('hex')]));
  const source=partHashes();
  const art=t=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(t)+']';
  const pic=art(targetName),other=art(siblingName);
  const drawings=async()=>(await preview('workbench')).workbook.sheets[0].drawings;
  const tree=async()=>(await drawings()).find(d=>d.name===targetName).tree;
  const settings=async()=>(await tree()).picture??{};
  const clickPoint=async(sel,x,y)=>{
    const p=await evaluate('(()=>{const b='+ui(sel)+'.getBoundingClientRect();return {x:b.x+b.width*'+x+',y:b.y+b.height*'+y+'}})()');
    for(const type of ['mouseMoved','mousePressed','mouseReleased']){
      await call('Input.dispatchMouseEvent',{type,...p,buttons:type==='mousePressed'?1:0,button:type==='mouseMoved'?'none':'left',clickCount:1});
    }
  };
  const select=async()=>{
    await wait(pic+'[data-picture-hit]');
    if(!await shown(pic+'.office-active-object'))await clickPoint(pic,.79,.5);
    await wait(pic+'.office-active-object');
    const tab='.document-ribbon [role=tab][aria-label="图片工具"]';
    if(!await shown(tool('色彩')))await click(tab);
    await wait(tool('色彩'));
  };
  const pixels=async(sel=pic)=>{
    await until(()=>evaluate(ui(sel+' img')+'?.naturalWidth===120 && '+ui(sel+' img')+'?.complete'),'decoded '+sel);
    return evaluate(`(()=>{
      const c=document.createElement('canvas');c.width=120;c.height=64;
      const g=c.getContext('2d');g.drawImage(${ui(sel+' img')},0,0);
      return [0,20,59,60,100,119].map(x=>Array.from(g.getImageData(x,32,1,1).data));
    })()`);
  };
  const original=await pixels(),sibling=await pixels(other);
  assert.deepEqual(sibling,original);assert.notDeepEqual(original[0],original.at(-1));
  const before=await drawings();
  await select();
  const tools=await evaluate('Array.from(document.querySelectorAll(".sheet-ribbon .office-group-controls button[aria-label],.sheet-ribbon .office-group-controls input[aria-label]"),n=>n.getAttribute("aria-label"))');
  console.log('picture ribbon',tools);
  assert.equal(tools[0],'更改图片');assert.equal(tools[1],'添加图片');
  for(const label of ['裁剪图片','增加亮度','降低亮度','图片边框','图片效果','设置透明色'])assert.ok(tools.includes(label),label);
  await shot('picture-tools');
  await prove('U-L14',{tools});
  const mode=async()=>(await settings()).mode??'auto';
  const adjustments=[];
  for(const [name,id] of [['灰度','grayscale'],['黑白','mono'],['冲蚀','wash'],['自动','auto']]){
    const prior=await mode();
    await select();await click(tool('色彩'));
    const labels=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),n=>n.getAttribute("aria-label"))');
    assert.deepEqual(labels,['自动','灰度','黑白','冲蚀']);
    await click(menu(name));await roundtrip(prior,id,mode);
    const samples=await pixels();
    console.log('picture color',name,samples[0],samples[4]);
    if(id==='grayscale')assert.ok(samples.every(([r,g,b])=>r===g&&g===b));
    if(id==='mono')assert.ok(samples.every(([r,g,b])=>r===g&&g===b&&[0,255].includes(r)));
    if(id==='wash')assert.ok(samples.every(([r,g,b],i)=>r>original[i][0]&&g>original[i][1]&&b>original[i][2]));
    if(id==='auto')assert.deepEqual(samples,original);
    adjustments.push({name,id,samples});
  }
  const level=async()=>(await settings()).brightness??0;
  await select();await click(tool('增加亮度'));await roundtrip(0,.1,level);
  const bright=await pixels();assert.ok(bright[0][1]>original[0][1]);
  await select();await click(tool('降低亮度'));await roundtrip(.1,0,level);
  assert.deepEqual(await pixels(),original);
  await prove('U-L19',{original,adjustments,bright});
  const transparent=async()=>(await settings()).transparent??'';
  const sample='.sheet-local-dialog img';
  const dialog=async()=>{await select();await click(tool('设置透明色'));await wait(sample);await until(()=>evaluate(ui(sample)+'.naturalWidth===120'),'load color sampler')};
  const old=(await status()).revision;
  await dialog();await clickPoint(sample,.75,.5);await esc();await gone(sample);assert.equal((await status()).revision,old);
  await dialog();await clickPoint(sample,.25,.5);
  const color='#'+original[0].slice(0,3).map(v=>v.toString(16).padStart(2,'0')).join('').toUpperCase();
  await until(()=>evaluate(ui('.sheet-local-dialog input[type=color]')+'.value.toUpperCase()==='+JSON.stringify(color)),'picked target RGB');
  await shot('picture-transparent');
  await click('.sheet-local-dialog '+button('应用'));await roundtrip('',color,transparent);
  const alpha=await pixels();console.log('Alpha',original,alpha);
  for(let i=0;i<alpha.length;i++){
    if(original[i][0]===original[0][0])assert.equal(alpha[i][3],0);
    else assert.deepEqual(alpha[i],original[i]);
  }
  await select();
  const hits=await evaluate(`(()=>{const rect=${ui(pic)}.getBoundingClientRect();
    return [.08,.25,.75,.92].map(x=>!!document.elementFromPoint(rect.left+rect.width*x,rect.top+rect.height*.5)?.closest('[data-drawing-id]'))})()`);
  assert.deepEqual(hits,[false,false,true,true]);
  await dialog();await click('.sheet-local-dialog '+button('取消透明色'));await roundtrip(color,'',transparent);
  assert.deepEqual(await pixels(),original);
  await dialog();await clickPoint(sample,.25,.5);await click('.sheet-local-dialog '+button('应用'));await roundtrip('',color,transparent);
  await prove('X21',{original,alpha,hits,color});
  const stroke=async()=>(await tree()).stroke??'';
  await select();await click(tool('图片边框'));await click(menu('标准色'));await click(menu('#FF0000'));
  await roundtrip('','#FF0000',stroke);
  assert.equal(await evaluate('getComputedStyle('+ui(pic+' img')+').outlineColor'),'rgb(255, 0, 0)');
  await select();await click(tool('图片效果'));await click(menu('发光'));await click(menu('6 px'));
  const glow=async()=>(await tree()).effects?.[0]?.kind??'';
  await roundtrip('','glow',glow);
  await select();await shot('picture-border');
  assert.match(await evaluate('getComputedStyle('+ui(pic+' img')+').filter'),/drop-shadow/);
  assert.deepEqual(await pixels(other),sibling);
  assert.deepEqual((await drawings()).slice(1),before.slice(1));
  await prove('X17',{stroke:await stroke(),glow:await glow(),source});
  await finish(async native=>{
    const d=native.drawings.find(d=>d.name===targetName);
    assert.equal(d.tree.stroke,'#FF0000');assert.equal(d.tree.effects[0].kind,'glow');assert.equal(d.tree.picture.transparent,color);
    assert.deepEqual(partHashes(),source);
    assert.deepEqual(await pixels(),alpha);assert.deepEqual(await pixels(other),sibling);
    return {color,stroke:d.tree.stroke,glow:d.tree.effects[0],media:source,alpha};
  });
}
