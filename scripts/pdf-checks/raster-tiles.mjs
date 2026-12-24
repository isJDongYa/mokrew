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
import {installed} from '../document-check.mjs';
import {canvas} from './support/raster.mjs';
import {engine, fixtures, out as output, sample} from './support/runtime.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join, resolve} from 'node:path';

import {test} from 'node:test';
const { createCanvas,loadImage,Image,DOMMatrix } = canvas;
import {tilesFixture, buildRasterTilesFixture, width, height, movedX, probes, expectedColor} from '../pdf-raster-tiles-fixture.mjs';

const { createPdfPreviewDocumentSource }=await engine('pdfEngine');
const { createPdf2DocumentSession }=await engine('editing/pdfDocumentSession');
const { parsePdfDocumentModel }=await engine('document/pdfDocumentModel');
const { replacePdfImageUrls }=await installed('document/dist/canvas/images.js');
const { renderPdfPageToCanvas }=await installed('document/dist/canvas/pdfCanvasDevice.js');
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});

async function verify(file,bytes,moved=false){
  const scale=2.25;
  const view=createPdfPreviewDocumentSource(file,bytes);
  const preview=await view.createPreviewSnapshot((_,id)=>'echo-resource:'+id);
  const [image]=preview.pages[0].images;
  assert.deepEqual([image.intrinsicWidth,image.intrinsicHeight,image.editablePlacement.x],[3600,2400,moved?movedX:0]);
  const page=await replacePdfImageUrls(preview.pages[0],async id=>{
    const { mimeType,buffer }=await view.readImageResourceBuffer(id);
    return `data:${mimeType};base64,${Buffer.from(buffer).toString('base64')}`;
  });
  const sharedImageCache=new Map();
  const runtime={page,renderResources:preview.renderResources,scale,sharedImageCache,
    browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}};
  const complete=createCanvas(1,1);
  await renderPdfPageToCanvas({...runtime,canvas:complete});
  const data=complete.getContext('2d');
  const phase=moved?'reopened':'original';
  const positions=[[0,0],[1024,0],[0,1024],[1024,1024],[2048,1024],[3072,2048]];
  for (const [x,y] of positions) {
    const tile={x,y,width:Math.min(1024,complete.width-x),height:Math.min(1024,complete.height-y)};
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({...runtime,canvas,rasterTile:tile});
    assert.deepEqual([canvas.width,canvas.height],[tile.width,tile.height]);
    const pixels=canvas.getContext('2d').getImageData(0,0,tile.width,tile.height).data;
    assert.deepEqual(pixels,data.getImageData(x,y,tile.width,tile.height).data,`tile ${phase} ${x}:${y}`);
    if (x===1024 && y===1024) writeFileSync(join(output,`pdf-69-${phase}-echo-tile.png`),canvas.toBuffer('image/png'));
  }
  assert.equal(sharedImageCache.size,1);
  await assert.rejects(renderPdfPageToCanvas({...runtime,canvas:createCanvas(1,1),rasterTile:{x:0,y:0,width:1,height:10000}}),
    error=>error.code==='pdf-render-canvas.invalid-tile');
  const popplerFile=join(output,`pdf-69-${phase}-poppler`);
  execFileSync('pdftoppm',['-r','72','-png','-singlefile',file,popplerFile]);
  const reference=createCanvas(width,height);
  const poppler=reference.getContext('2d');
  poppler.drawImage(await loadImage(popplerFile+'.png'),0,0);
  for (const [x,y] of probes) {
    const expected=expectedColor(x,y,moved);
    for(const pixels of [data.getImageData(Math.floor(x*scale),Math.floor((height-y)*scale),1,1).data,
      poppler.getImageData(x,height-y,1,1).data]) {
      assert.ok(pixels[3]===255 && expected.every((channel,index)=>Math.abs(channel-pixels[index])<9),`${phase} ${x},${y} ${pixels} ${expected}`);
    }
  }
  return image;
}

test('High-resolution destination tiles match the original path, sharing image loads and preserving the placed raster after native save',async()=>{

  const source=join(fixtures,tilesFixture);
  const original=sample(tilesFixture);
  assert.deepEqual(original,buildRasterTilesFixture());
  const image=await verify(source,original);
  const session=createPdf2DocumentSession(source,original);
  assert.equal(session.apply({kind:'pdf.setImagePlacement',pageNumber:1,imageName:image.name,target:image.editTarget,
    ...image.editablePlacement,x:movedX}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const target=join(output,'pdf-69-native-qualified-tiles-reopened.pdf');
  writeFileSync(target,saved);
  const before=parsePdfDocumentModel(original), after=parsePdfDocumentModel(saved);
  assert.deepEqual(after.resolve(ref(5)),before.resolve(ref(5)));
  await verify(target,saved,true);
});

test('Fractional CropBox keeps the exact baseline and the outermost pixel of the bottom-right tile',async()=>{
  const source=join(fixtures,tilesFixture);
  const doc=createPdf2DocumentSession(source,sample(tilesFixture));
  const initial=doc.ast();
  assert.equal(doc.apply({operation:'setPageGeometry',pageNumber:1,cropBox:[15,590,315.25,790.375]}).changed,true);
  const edited=doc.ast();
  doc.undo();
  assert.equal(doc.ast(),initial);
  doc.redo();
  assert.equal(doc.ast(),edited);
  const pdf=join(output,'fractional.pdf');
  writeFileSync(pdf,doc.serialize());
  const view=createPdfPreviewDocumentSource(pdf,readFileSync(pdf));
  const preview=await view.createPreviewSnapshot((_,id)=>'echo-resource:'+id);
  const page=await replacePdfImageUrls(preview.pages[0],async id=>{
    const {mimeType,buffer}=await view.readImageResourceBuffer(id);
    return `data:${mimeType};base64,${Buffer.from(buffer).toString('base64')}`;
  });
  assert.deepEqual([page.width,page.height],[300.25,200.375]);
  const render=async rasterTile=>{
    const canvas=createCanvas(1,1),ctx=canvas.getContext('2d'),transforms=[];
    const transform=ctx.setTransform.bind(ctx);
    ctx.setTransform=(...args)=>{transforms.push(args);return transform(...args)};
    await renderPdfPageToCanvas({canvas,page,renderResources:preview.renderResources,scale:1,devicePixelRatio:2,rasterTile,
      browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}});
    assert.equal(transforms[1][5],400.75-(rasterTile?.y??0));
    return ctx;
  };
  const full=await render(),tile=await render({x:128,y:8,width:473,height:393});
  assert.deepEqual([full.canvas.width,full.canvas.height],[601,401]);
  const region=full.getImageData(128,8,473,393).data;
  assert.ok(region.some(v=>v>0));
  assert.deepEqual(tile.getImageData(0,0,473,393).data,region);
});
