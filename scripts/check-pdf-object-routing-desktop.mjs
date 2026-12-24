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
import { benchTab, draftFinalizeFixtures, hash, prepare, press, profile } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createCanvas} from '@napi-rs/canvas';
import {checkPdfInPlacePictureEditingDesktop,pdfPictureEditFixtures} from './check-pdf-picture-edit-desktop.mjs';
import {action,stage} from './check-pdf-core-metrics-desktop.mjs';
import {exposePdfRibbonCommand as expose,gesture,openText,key,historyStep,waitPage} from './check-pdf-local-desktop.mjs';
export {pdfPictureEditFixtures,draftFinalizeFixtures};
const canal='pdf-57-canal-shared-image-occurrences.pdf';
export const imageFixtures=[canal];
async function crop(ctx,compact){
  await checkPdfInPlacePictureEditingDesktop(ctx,{
    ...profile(ctx,compact),
    async crop(){
      await ctx.until(()=>ctx.evaluate('!!'+ctx.ui('.document-ribbon [role=tab][aria-label="图片格式"]')),'mount contextual picture tab');
      await benchTab(ctx,'图片格式');
      await press(ctx,await expose(ctx,'在页上裁剪图片'));
      await ctx.shot('pdf-image-crop-start');
    },
    restore:async()=>{if(compact)await ctx.toggleMax(true)},
  });
}
export const cropWide=ctx=>crop(ctx,false);
export const cropCompact=ctx=>crop(ctx,true);

const pointAt=async(ctx,x,y,width=520,height=370)=>{
  const {ui,evaluate,until}=ctx;
  return until(()=>evaluate(`(()=>{
    const surface=${ui(stage(1)+' .pdf-surface')},r=surface?.getBoundingClientRect();
    if(!r?.width)return;
    const x=r.left+r.width*${x/width},y=r.top+r.height*${1-y/height};
    return document.elementFromPoint(x,y)?.closest('.pdf-stage')===surface.closest('.pdf-stage')?{x,y}:undefined;
  })()`),'touch visible page '+x+','+y);
};
const selectedImage=stage(1)+' .pdf-image-transform';
async function content(ctx,compact){
  const {evaluate,ui,until}=ctx;
  const {status,query,record,path,source}=await prepare(ctx,compact,canal);
  const previous=(await query('objects',{page:1})).items;
  const image=await pointAt(ctx,287,206);
  const filter=async (only)=>{
    await benchTab(ctx,'编辑');
    await press(ctx,await expose(ctx,'编辑内容'));
    await press(ctx,'[role^=menuitem][aria-label="'+(only?'仅文字':'文字和图形')+'"]');
    await until(()=>evaluate(ui('.pdf-document')+'.hasAttribute("data-pdf-text-only")==='+only),'activate content scope '+only);
    if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  };
  const visible=()=>evaluate('!!'+ui(selectedImage));
  await gesture(ctx,image);
  await until(visible,'select image before filtering');
  await record('image-selected',image);
  await filter(true);
  await until(async()=>!(await visible()),'clear stale image handles');
  await gesture(ctx,image);
  const notice='.pdf-selection-status:not([hidden])';
  await until(()=>evaluate(ui(notice)+'?.textContent==="仅可选择文字" && !!'+ui(notice)+'?.offsetWidth'),'show the active scope');
  await record('filtered-click',image);
  const to=await pointAt(ctx,312,187);
  await gesture(ctx,image,to,true);
  assert.equal(await visible(),false);
  assert.equal((await status()).cursor,0);
  assert.deepEqual((await query('objects',{page:1})).items,previous);
  await record('filtered-drag',to);
  const line=(await query('text',{page:1})).items.find(item=>item.text.length>4);
  await openText(ctx,line.text,2);
  await record('text-remains-editable');
  await key(ctx,'Escape',27);
  await filter(false);
  await gesture(ctx,image);
  await until(visible,'restore image target');
  await record('graphics-restored',image);
  assert.equal((await status()).dirty,false);
  assert.equal(hash(readFileSync(path)),source);
}
export const textWide=ctx=>content(ctx,false);
export const textCompact=ctx=>content(ctx,true);

// The overlay covers the second, independently addressable use of Shared.
async function transparent(ctx, compact) {
  const {call,hit,ui,evaluate,project,savedChecklistSamples,until}=ctx;
  const {query,status,persist,record,source,path}=await prepare(ctx,compact,canal);
  const pic='local-alpha-plate.png',canvas=createCanvas(120,80),g=canvas.getContext('2d');
  g.fillStyle='#00bb66';g.fillRect(0,0,60,80);
  const png=canvas.toBuffer('image/png');
  writeFileSync(join(project,pic),png);
  writeFileSync(join(savedChecklistSamples,pic),png);
  const images=async()=> (await query('objects',{page:1})).items.filter(x=>x.type==='image')
    .map(({item:{name,transform,width,height}})=>({name,transform,width,height}));
  const original=await images();
  const ghost=stage(1)+' .pdf-image-placement-ghost';
  const mouse=(type,p,held=false)=>call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:held?1:0,clickCount:type==='mouseMoved'?0:1});
  const drag=async(cancel)=>{
    await benchTab(ctx,'编辑');
    await press(ctx,await expose(ctx,'在页上放置图片'));
    await hit('choose transparent image','.path-picker[open] .path-picker-row[data-path='+JSON.stringify(join(project,pic))+']');
    await hit('confirm local file','.path-picker[open] '+action('确认')+':enabled');
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="image-point"'),'arm drag placement');
    const from=await pointAt(ctx,222,269), to=await pointAt(ctx,382,161);
    await mouse('mouseMoved',from);
    await mouse('mousePressed',from,true);
    await mouse('mouseMoved',to,true);
    const preview=await until(()=>evaluate(`(()=>{
      const img=${ui(ghost)};
      if (!img?.naturalWidth)return;
      const r=img.getBoundingClientRect(),style=getComputedStyle(img);
      const c=document.createElement('canvas');c.width=img.naturalWidth;c.height=img.naturalHeight;
      const g=c.getContext('2d');g.drawImage(img,0,0);
      return {x:r.left,y:r.top,width:r.width,height:r.height,background:style.backgroundColor,opacity:+style.opacity,
        left:g.getImageData(10,20,1,1).data[3],right:g.getImageData(110,20,1,1).data[3]};
    })()`),'show drag-sized transparent bitmap');
    assert.equal(preview.left,255);assert.equal(preview.right,0);
    assert.ok(preview.opacity>0 && preview.opacity<1);assert.equal(preview.background,'rgba(0, 0, 0, 0)');
    for(const [a,b] of [[from.x,preview.x],[from.y,preview.y],[to.x-from.x,preview.width],[to.y-from.y,preview.height]])
      assert.ok(Math.abs(a-b)<2,JSON.stringify({from,to,preview}));
    await record(cancel?'drag-before-escape':'drag-before-release',to,{preview,from,to});
    if(cancel)await key(ctx,'Escape',27);
    await mouse('mouseReleased',to);
    await until(()=>evaluate('!'+ui(ghost)+' && !'+ui('.pdf-document')+'?.dataset.pdfDrawing'),'remove preview');
  };
  const before=await status();
  const resources=await query('objects',{page:1});
  await drag(true);
  const after=await status();
  for(const k of ['dirty','revision','cursor'])assert.equal(after[k],before[k]);
  assert.deepEqual(await query('objects',{page:1}),resources);
  assert.equal(hash(readFileSync(path)),source);
  await record('drag-canceled',undefined,{revision:before.revision,cursor:after.cursor,source,original});
  await drag(false);
  await until(async()=> (await images()).length===3,'insert one image');
  const inserted=await images(),top=inserted.at(-1);
  assert.deepEqual(inserted.slice(0,2),original);
  assert.equal(top.width,120);assert.equal(top.height,80);
  assert.notEqual(top.name,'Shared');
  top.transform.forEach((v,i)=>assert.ok(Math.abs(v-[160,0,0,108,222,161][i])<=4,JSON.stringify(top)));
  const frame=async(expected,label)=>{
    // The history cursor can advance before the old page surface is replaced.
    await waitPage(ctx);
    const at=await pointAt(ctx,267,207);
    await gesture(ctx,at);
    const b=await until(()=>evaluate(`(()=>{
      const t=${ui(selectedImage+' svg > polygon')},s=${ui(stage(1)+' .pdf-surface')};
      if(!t||!s)return;
      const r=s.getBoundingClientRect(),p=t.getBoundingClientRect();
      const box=[(p.left-r.left)*520/r.width,(r.bottom-p.bottom)*370/r.height,p.width*520/r.width,p.height*370/r.height];
      return Math.abs(box[2]-${expected.transform[0]})<2?box:null;
    })()`),'active boundary matches '+label);
    [4,5,0,3].forEach((i,j)=>assert.ok(Math.abs(b[j]-expected.transform[i])<2,JSON.stringify({b,expected})));
    await record(label,at,{expected,b});
  };
  await historyStep(ctx,'撤销',0); assert.deepEqual(await images(),original);
  await historyStep(ctx,'重做',1); assert.deepEqual(await images(),inserted);
  const editAgain=async()=>{
    const at=await pointAt(ctx,267,207);
    await gesture(ctx,at);
    assert.equal(await evaluate('!!'+ui(selectedImage)),false);
    await hit('enter editor again after read-only verification','button.document-mode[aria-label="编辑"]');
    await benchTab(ctx,'编辑');
  };
  await persist('overlaid-plate');
  assert.deepEqual(await images(),inserted);
  await editAgain();
  await frame(top,'overlaid-reopened');
  const cursor=(await status()).cursor;
  await benchTab(ctx,'图片格式');
  await press(ctx,await expose(ctx,'删除选中图片'));
  await until(async()=> (await images()).length===2,'remove top image');
  assert.deepEqual(await images(),original);
  await frame(original[1],'lower-after-delete');
  await historyStep(ctx,'撤销',cursor); assert.deepEqual(await images(),inserted);
  await frame(top,'upper-restored');
  await historyStep(ctx,'重做',cursor+1); assert.deepEqual(await images(),original);
  await persist('removed-overlay');
  assert.deepEqual(await images(),original);
  await editAgain();
  await frame(original[1],'lower-reopened');
}
export const alphaWide=ctx=>transparent(ctx,false);
export const alphaCompact=ctx=>transparent(ctx,true);
