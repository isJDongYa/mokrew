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
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const fixture='pdf-47-viewport-physical-scale.pdf';
export const pdfRegionSplitFixtures=[fixture];
const canvas=n=>`.pdf-stage[data-page="${n}"] canvas.pdf-page`;
const pageInput='.document-reading-controls:not([hidden]) input[aria-label="页码"]';

export async function checkPdfRegionSplitDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}=context;
  const source=join(project,fixture);
  const folder=savedChecklistSamples ?? project;
  mkdirSync(folder,{recursive:true});
  const raster=(page,name)=>{
    const output=join(folder,name);
    execFileSync('pdftoppm',['-cropbox','-r','36','-f',String(page),'-l',String(page),'-png','-singlefile',source,output]);
    return output+'.png';
  };
  const original=raster(2,'pdf-47-original-rotated-region');
  const read=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  await resize(1540,970);
  await openOffice(fixture,canvas(1));
  const description=(await read(2)).pages[0];
  assert.equal(description.rotation,90);
  await valueOf(pageInput,'2');
  await until(()=>evaluate(`${ui('.pdf-page-status')}?.textContent.includes('2 /')`),'show the rotated source page');
  await hit('enter the PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('select the rotated source in the editor','.office-nav [data-office-pdf-page="2"]');
  await hit('show native page operations','.document-ribbon [role=tab][aria-label="页面"]');
  await hit('split the original into two side-by-side pages','.document-ribbon button[aria-label="分割当前页面"]');
  assert.equal(await evaluate(`${ui('.form-popover input[aria-label="列数"]')}?.value`),'2');
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await waitForForm();
  await until(async()=>(await read(2)).pageCount===4,'create two independent native page trees in the expected sequence');
  const cycle=async(before,after)=>{
    for (const [history,count] of [['撤销',before],['重做',after]]) {
      const sel='.office-quick-actions button[aria-label="'+history+'"]:enabled';
      await until(()=>evaluate('Boolean('+ui(sel)+')'),'history is available for '+history);
      await hit('page operations '+history,sel);
      await until(async()=>(await read(2)).pageCount===count,'verify page count after '+history);
    }
  };
  await cycle(3,4);
  await saveDocument();
  await reopenSavedOffice(fixture,canvas(1));
  const after=await Promise.all([2,3].map(async page=>(await read(page)).pages[0]));
  assert.ok(after.every(page=>page.rotation===90 && page.width===description.width/2 && page.height===description.height));
  assert.equal(after[0].cropBox[3],after[1].cropBox[1]);
  const bitmaps=await Promise.all([original,raster(2,'pdf-47-split-left'),raster(3,'pdf-47-split-right')].map(async path=>{
    const image=await loadImage(path), c=createCanvas(image.width,image.height), ctx=c.getContext('2d');
    ctx.drawImage(image,0,0);
    return { width:image.width,height:image.height,sample:(x,y)=>Array.from(ctx.getImageData(x,y,1,1).data) };
  }));
  const [whole,left,right]=bitmaps;
  assert.ok(Math.abs(whole.width-left.width-right.width)<=2 && whole.height===left.height && whole.height===right.height);
  for (const [part,offset] of [[left,0],[right,whole.width-right.width]]) {
    let same=0,total=0;
    for (let y=8;y<part.height-8;y+=11) for(let x=8;x<part.width-8;x+=11) {
      if (part.sample(x,y).every((channel,index)=>Math.abs(channel-whole.sample(x+offset,y)[index])<18)) same++;
      total++;
    }
    assert.ok(same/total>.9,'each split region paints the original pixels at the corresponding position');
  }
  for (const number of [2,3]) {
    await valueOf(pageInput,String(number));
    await until(()=>evaluate(`Boolean(${ui(canvas(number))}) && ${ui('.pdf-page-status')}?.textContent.includes(${JSON.stringify(number+' /')})`),'paint reopened region '+number);
    await shot('checklist-pdf-region-split-reopened-'+number);
  }
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-47-two-native-page-regions-reopened.pdf'));
  await hit('edit split copy','button.document-mode[aria-label="编辑"]');
  await hit('select left region','.office-nav [data-office-pdf-page="2"]');
  await until(()=>evaluate(`Boolean(${ui('.office-nav [data-office-pdf-page="2"][aria-current="page"]')})`),'the left thumbnail is the active page');
  await hit('return to page operations','.document-ribbon [role=tab][aria-label="页面"]');
  await hit('stitch both halves','.document-ribbon button[aria-label="拼接页面"]');
  const range=await evaluate(`${ui('.form-popover input[aria-label="拼接页码范围"]')}?.value`);
  assert.equal(range,'2-3','active page '+await evaluate(`${ui('.office-nav [data-office-pdf-page][aria-current="page"]')}?.dataset.officePdfPage`)+' default range '+range);
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await waitForForm();
  await until(async()=>(await read(2)).pageCount===3,'both regions stitched');
  await cycle(4,3);
  await saveDocument();
  await reopenSavedOffice(fixture,canvas(1));
  const combined=(await read(2)).pages[0];
  assert.deepEqual([combined.width,combined.height,combined.rotation],[description.width,description.height,0]);
  const bitmap=await loadImage(raster(2,'pdf-47-stitched'));
  assert.deepEqual([bitmap.width,bitmap.height],[whole.width,whole.height]);
  const ctx=createCanvas(bitmap.width,bitmap.height).getContext('2d');
  ctx.drawImage(bitmap,0,0);
  const data=ctx.getImageData(0,0,bitmap.width,bitmap.height).data;
  let same=0;
  for(let y=0;y<bitmap.height;y++) for(let x=0;x<bitmap.width;x++){
    if(whole.sample(x,y).every((v,i)=>Math.abs(v-data[(y*bitmap.width+x)*4+i])<18))same++;
  }
  const fraction=same/(bitmap.width*bitmap.height);
  console.log('stitched native visible area agreement',fraction);
  assert.ok(fraction>.99);
  writeFileSync(join(folder,'stitch.json'),JSON.stringify({before:description.cropBox,rotation:description.rotation,
    parts:after.map(p=>p.cropBox),joined:combined.cropBox,agreement:fraction,pixels:bitmap.width*bitmap.height}));
  await valueOf(pageInput,'2');
  await until(()=>evaluate(`Boolean(${ui(canvas(2))}) && ${ui('.pdf-page-status')}?.textContent.includes('2 /')`),'paint stitched page');
  await shot('checklist-pdf-region-stitched-reopened');
  if(savedChecklistSamples)copyFileSync(source,join(savedChecklistSamples,'pdf-47-stitched-reopened.pdf'));
  passed('PDF-E115');
}
