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
import {createHash} from 'node:crypto';
export const pdfLateTileFixtures=['arch07-raster720-2d4f61427a3a.pdf'];
export async function checkPdfLateTileDesktop(ctx){
  const {openOffice,resize,savedChecklistSamples,project,ui,until,hit,shot,evaluate,valueOf}=ctx;
  const reader='.document-reading-controls:not([hidden])';
  const stage=n=>'.pdf-stage[data-page="'+n+'"]:not([hidden])';
  const go=n=>valueOf(reader+' input[type=number]',String(n));
  const zoom=n=>valueOf(reader+' input[data-zoom]',String(n));
  const source=()=>createHash('sha256').update(readFileSync(join(project,pdfLateTileFixtures[0]))).digest('hex');
  const initial=source();
  await resize(1420,970);
  await openOffice(pdfLateTileFixtures[0],stage(1)+' canvas.pdf-page');
  await hit('single page',reader+' button[aria-label="单页查看"]');
  await zoom(50);
  await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent==="50%"&&!!'+ui(stage(1)+' canvas.pdf-page')+'?.width'),'first page');
  const observe=()=>evaluate(`(()=>{
    const r=window.rasterTrace,c=r.tile,layer=r.layer;
    return {width:c?.width,height:c?.height,mounted:c?.isConnected,layer:layer?.isConnected,
      bytes:layer?.dataset.tileBytes,images:layer?.dataset.imageEntries,decoded:layer?.dataset.imageBytes,
      released:r.released,held:r.held};
  })()`);
  const last=()=>until(()=>evaluate(`(()=>{
    const p=${ui(stage(720))},c=p?.querySelector('canvas.pdf-page');
    if(!c?.width||p.querySelector('.pdf-page-loading')||!p.querySelector('.pdf-text')?.textContent.includes('PAGE 0720')
       || ${ui('.pdf-zoom-status')}?.textContent!=='100%')return;
    const bytes=c.getContext('2d').getImageData(0,0,c.width,c.height).data;
    let ink=0,h=0;
    for(let i=0;i<bytes.length;i+=4){
      if(bytes[i+3]&&bytes[i]<120)ink++;
      h=Math.imul(h^bytes[i],16777619);
    }
    if(ink>100)return {h,ink,width:c.width,height:c.height,tiles:p.querySelectorAll('canvas.pdf-page-tile').length};
  })()`),'last page is present',60000);
  // Delay delivery of one real decode, leaving the canvas, renderer and abort signal intact.
  await evaluate(`(()=>{
    const r=window.rasterTrace={held:0,released:0};
    const original=window.Image,context=HTMLCanvasElement.prototype.getContext;
    HTMLCanvasElement.prototype.getContext=function(...args){
      if(!r.tile&&this.classList.contains('pdf-page-tile')){
        r.tile=this;r.layer=document.querySelector('.pdf-stage[data-page="1"] .pdf-page-tiles');
      }
      return context.apply(this,args);
    };
    window.Image=class extends original{
      set onload(fn){
        if(!r.tile||r.intercept)return void(super.onload=fn);
        r.intercept=true;
        super.onload=(event)=>{
          r.held++;r.deliver=()=>{r.released++;fn.call(this,event)};
        };
      }
    };
    r.restore=()=>{window.Image=original;HTMLCanvasElement.prototype.getContext=context};
  })()`);
  const report={initial};
  try{
    await zoom(400);
    await until(async()=>(await observe()).held===1,'hold first tile decode',20000);
    report.pending=await observe();
    assert.ok(report.pending.width&&report.pending.height&&!report.pending.mounted&&report.pending.layer);
    await evaluate('window.rasterTrace.restore()');
    await go(720);await zoom(100);
    report.before=await last();
    report.detached=await observe();
    assert.equal(report.detached.layer,false);
    assert.ok(report.detached.width>0);
    await evaluate('window.rasterTrace.deliver()');
    await until(async()=>(await observe()).width===0,'retired canvas released');
    report.done=await observe();
    assert.deepEqual(report.done,{width:0,height:0,mounted:false,layer:false,bytes:'0',images:'0',decoded:'0',held:1,released:1});
    report.after=await last();
    assert.deepEqual(report.after,report.before);
    await shot('pdf-720-late-decoded-first-page');
    report.again=[];
    for(const level of [375,400]){
      await go(1);await zoom(level);
      const first=await until(()=>evaluate(`(()=>{
        const p=${ui(stage(1))},layer=p?.querySelector('.pdf-page-tiles');
        const tiles=layer?.querySelectorAll('canvas.pdf-page-tile');
        if(!tiles?.length||Number(layer.dataset.imageBytes)<1||${ui('.pdf-zoom-status')}?.textContent!==${JSON.stringify(level+'%')})return;
        return {bytes:layer.dataset.tileBytes,images:layer.dataset.imageEntries,tiles:tiles.length};
      })()`),'return to a fresh tile',40000);
      await go(720);await zoom(100);
      const end=await last();assert.deepEqual(end,report.before);
      report.again.push({level,first,end});
    }
    assert.equal(source(),initial);
    writeFileSync(join(savedChecklistSamples,'retirement.json'),JSON.stringify(report,null,2));
  }catch(err){
    console.log('Pending tile',JSON.stringify(await observe()),JSON.stringify(report));
    await shot('pdf-720-failure');throw err;
  }finally{await evaluate('window.rasterTrace.restore()')}
}
