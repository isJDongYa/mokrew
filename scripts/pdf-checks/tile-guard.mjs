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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { canvas } from './support/raster.mjs';
import * as fs from 'node:fs';
import * as processes from 'node:child_process';
import { join } from 'node:path';
const {create} = await installed('growth.document.pdf/dist/format.js');
const {pdfTileReplayBounds,renderPdfPageToCanvas} = await installed('document/dist/canvas/pdfCanvasDevice.js');
const {pptxPictureCanvas,encodePptxPicture,decodePptxStaticPicture} = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/pictureRaster.js');
import { out, sample, sha, save } from './support/runtime.mjs';

// Exercise the presentation image caller on the same native canvas module.
function picture(){
  const ctx=pptxPictureCanvas(48,32);
  const defaults=()=>{
    const {a,b,c,d,e,f}=ctx.getTransform();
    return [a,b,c,d,e,f,ctx.globalAlpha,ctx.globalCompositeOperation,ctx.lineWidth];
  };
  const start=defaults();
  assert.deepEqual(start,[1,0,0,1,0,0,1,'source-over',1]);
  ctx.save();
  ctx.transform(0,1,-1,0,24,4);
  ctx.fillStyle='#a36021';
  ctx.fillRect(3,4,10,12);
  ctx.beginPath();
  ctx.moveTo(0,0);ctx.lineTo(20,3);ctx.lineTo(17,19);ctx.closePath();
  ctx.globalAlpha=.5;ctx.stroke();
  ctx.restore();
  assert.deepEqual(defaults(),start);
  assert.deepEqual([...ctx.getImageData(16,15,1,1).data],[163,96,33,255]);
  const png=encodePptxPicture(ctx,'image/png');
  const decoded=decodePptxStaticPicture(png,'image/png');
  assert.deepEqual([decoded.width,decoded.height],[48,32]);
  return {start,png:sha(png)};
}
const name='arch07-input-62a98455f55e.pdf';
const report={name,source:sha(sample(name)),before:picture(),cases:[]};
const driver=create({context:async()=>canvas},fs,processes);
await driver.open({id:name,name,path:join(out,name),bytes:sample(name),history:[],cursor:0,cleanCursor:0});
const doc=driver.get(name).native;
doc.apply({operation:'addVectorShape',shape:'line',pageNumber:1,x:208.375,y:273.625,width:228.25,height:18.125,
  strokeWidth:.65,strokeColor:[.1,.25,.5]});
const {pages:[page],renderResources}=await driver.project(name,{view:'workbench',page:1,pageLimit:1});
const browserRuntime={window:{Image:canvas.Image,DOMMatrix:canvas.DOMMatrix,DOMException},
  document:{createElement:()=>canvas.createCanvas(1,1)}};
async function render(scale,rasterTile,signal){
  const surface=canvas.createCanvas(1,1);
  await renderPdfPageToCanvas({canvas:surface,page,renderResources,scale,signal,browserRuntime,rasterTile});
  return surface;
}
for(const [scale,tile] of [
  [1.5,{x:481,y:655,width:320,height:310}],
  [4,{x:1288,y:1748,width:1024,height:1024}],
  [5,{x:1610,y:2185,width:1024,height:1024}],
  [8,{x:2576,y:3496,width:1024,height:1024}],
  [4,{x:1576,y:2334,width:824,height:546}],
]){
  const bitmap={width:page.width*scale,height:page.height*scale};
  const guard=pdfTileReplayBounds(page.renderOps,bitmap,tile);
  assert.ok(guard.width<=4096&&guard.height<=4096&&guard.width*guard.height<=8388608);
  assert.equal(guard.x,scale>4?tile.x-936:0);
  assert.equal(guard.y,scale>4?tile.y-936:0);
  assert.ok(guard.x+guard.width<=bitmap.width&&guard.y+guard.height<=bitmap.height);
  assert.equal(pdfTileReplayBounds([{type:'drawImage'}],bitmap,tile),tile);
  const whole=await render(scale),partial=await render(scale,tile);
  const expected=whole.getContext('2d').getImageData(tile.x,tile.y,tile.width,tile.height).data;
  const observed=partial.getContext('2d').getImageData(0,0,tile.width,tile.height).data;
  let changed=0,border=0,max=0,alpha=0,maxComposited=0; const sample=[];
  for(let i=0;i<expected.length;i+=4){
    const x=i/4%tile.width,y=Math.floor(i/4/tile.width);
    const delta=Math.max(...[0,1,2,3].map(c=>Math.abs(expected[i+c]-observed[i+c])));
    if(delta){
      alpha=Math.max(alpha,Math.abs(expected[i+3]-observed[i+3]));
      const white=(data,c)=>255-(255-data[i+c])*data[i+3]/255;
      maxComposited=Math.max(maxComposited,...[0,1,2].map(c=>Math.abs(white(expected,c)-white(observed,c))));
      if(sample.length<4)sample.push({x,y,want:[...expected.slice(i,i+4)],got:[...observed.slice(i,i+4)]});changed++;max=Math.max(max,delta);if(Math.min(x,y,tile.width-1-x,tile.height-1-y)<3)border++;}
  }
  report.cases.push({scale,tile,guard,changed,max,border,alpha,maxComposited,sample,expected:sha(expected),observed:sha(observed)});
  save('guard',report);
  assert.equal(changed,0);
}
const huge={x:900,y:1100,width:4096,height:1024};
assert.equal(pdfTileReplayBounds(page.renderOps,{width:10000,height:12000},huge),huge);
await assert.rejects(render(1.5,report.cases[0].tile,AbortSignal.abort()),{name:'AbortError'});
report.after=picture();
assert.deepEqual(report.after,report.before);
save('guard',report);
