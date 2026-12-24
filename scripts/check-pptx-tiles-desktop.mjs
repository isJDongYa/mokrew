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
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const name='pptx-24-picture-colour-and-luminance.pptx';
export const pptxTileFixtures=[name];

export async function checkPptxTilesDesktop(context) {
  const {openOffice,activeDocument,resize,host,evaluate,ui,until,shot,passed,tree,project,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,name);
  const session=open(path,readFileSync(path));
  const tile={scaleX:20,scaleY:25,offsetX:114300,offsetY:57150,alignment:'tl',flip:'xy'};
  const target={slideId:'256',shapeId:'6'};
  try {
    session.apply({kind:'presentation.setImageFillMode',...target,fillMode:'tile',tile});
    writeFileSync(path,session.serialize());
  } finally {session.close()}
  await resize(1600,984);
  const paper='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  await openOffice(name,paper);
  const id=await activeDocument();
  const review=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector:{scope:'shape',...target}});
  const {bounds,naturalSize,tile:read,fillMode}=review.content.pptx.shape;
  assert.equal(fillMode,'tile');
  assert.deepEqual(read,tile);
  const image=id=>paper+' [data-slide-text-object="slide:'+id+'"] .slide-picture-frame > img';
  await until(()=>evaluate(ui(image(6))+'?.naturalWidth>0 && '+ui(image(8))+'?.naturalWidth===480'),'decode the tiled presentation image');
  const expected=[[20,20],[140,20],[260,20],[20,180],[140,180],[260,180]];
  const check=await evaluate(`(() => {
    const img=${ui(image(6))}, other=${ui(image(8))};
    const sample=(image,width,height)=>{
      const canvas=document.createElement('canvas');
      canvas.width=width;canvas.height=height;
      const ctx=canvas.getContext('2d',{willReadFrequently:true});
      ctx.drawImage(image,0,0,width,height);
      return (x,y)=>[...ctx.getImageData(x,y,1,1).data];
    };
    const source=sample(other,480,240), bounds=${JSON.stringify(bounds)}, props=${JSON.stringify(tile)};
    const points=${JSON.stringify(expected)};
    const result=sample(img,1400,800);
    const tiles=[];
    for(let row=0;row<2;row++) for(let col=0;col<3;col++) {
      tiles.push(points.map(([x,y])=>{
        const u=(col%2 ? 480-x : x)/480, v=(row%2 ? 240-y : y)/240;
        return result((props.offsetX+(col+u)*914400)*1400/bounds.width,
          (props.offsetY+(row+v)*571500)*800/bounds.height);
      }));
    }
    return {source:points.map(([x,y])=>source(x,y)),tiles,svg:img.src.startsWith('data:image/svg+xml')};
  })()`);
  assert.equal(check.svg,true);
  assert.equal(new Set(check.source.map(p=>p.join())).size,6);
  for(const rectangle of check.tiles) assert.deepEqual(rectangle,check.source);
  await shot('pptx-picture-tiling-shared-image');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'picture-tiles.json'),JSON.stringify({name,target,tile,bounds,naturalSize,check},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'picture-tiles.pptx'),readFileSync(path));
  }
  passed('PC-090');
}
