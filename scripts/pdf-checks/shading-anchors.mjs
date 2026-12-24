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
import test from 'node:test';
import assert from 'node:assert/strict';
import { canvas } from './support/raster.mjs';
const {createCanvas} = canvas;
import { colorFixture, colorProbes } from '../pdf-color-shading-fixture.mjs';
import { parse, sample, engine, save, sha } from './support/runtime.mjs';

const {renderPdfPageToCanvas:paint} = await installed('document/dist/canvas/pdfCanvasDevice.js');
const {createPdfPreviewDocumentSourceFromAst:project}=await engine('pdfEngine');
const bitmap=async(page,scale,rasterTile)=>{
  const canvas=createCanvas(1,1);
  await paint({page,scale,rasterTile,canvas,renderResources:page.renderResources,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  const {width,height}=canvas;
  const {data}=canvas.getContext('2d').getImageData(0,0,width,height);
  return (x,y)=>[...data.subarray((y*width+x)*4,(y*width+x)*4+4)];
};
const error=(a,b)=>Math.max(...b.map((x,i)=>Math.abs(x-a[i])));

test('PDF-K-075 calibrated axis, radial, meshes, node transitions and both tile types at fractional zoom and pan',async()=>{
  const bytes=sample(colorFixture);
  const ast=parse(bytes);
  const {pages,renderResources}=await project(colorFixture,ast).createPreviewSnapshot((_,id)=>id);
  const results=[];
  for(const source of pages) {
    const page={...source,renderResources};
    const p=page.pageNumber;
    for(const scale of [1,1.125,1.25,1.375,1.5,1.625,1.75,1.875,2,2.5,3]) {
      const px=await bitmap(page,scale);
      const at=(x,y)=>px(Math.floor(x*scale),Math.floor(y*scale));
      const probes=colorProbes[p-1].filter(v=>p===2 || v.name.includes('pattern'));
      const row={page:p,scale,samples:probes.length};
      for(const {x,y,value,name,tolerance} of probes) {
        const actual=at(x,y);
        assert.ok(error(actual,value)<=tolerance,JSON.stringify({name,scale,x,y,value,actual,tolerance}));
      }
      // Tile phase is defined in default user space, across all q/cm pairs.
      const hits=[];
      const y=Math.floor((p===1?294:282)*scale);
      const isInk=p===1?c=>c[0]<150:c=>c[1]<150;
      for(let i=Math.ceil((p===1?9:405)*scale);i<(p===1?116:462)*scale;i++) {
        if(isInk(px(i,y))!==isInk(px(i-1,y)))hits.push(i/scale);
      }
      const expected=p===1?Array.from({length:9},(_,i)=>[13+i*12,17+i*12]).flat():[408,417,432,441,456];
      assert.equal(hits.length,expected.length,JSON.stringify({p,scale,hits,expected}));
      row.phaseError=error(hits,expected)*scale;
      assert.ok(row.phaseError<=1.001,JSON.stringify({p,scale,hits,expected}));
      if(p===2) {
        assert.ok(at(4,75)[0]>240 && at(122,75)[0]>240);
        assert.ok(at(61,184)[0]>90 && at(64,184)[1]>90);
        assert.ok(at(268,31)[0]>240 && at(268,34)[0]<65);
      }
      let maximum=0,points=0;
      for(let step=0;step<6;step++) {
        const x=Math.floor((p===1?16:385)*scale)+step*3;
        const top=Math.floor((p===1?267:52)*scale)+step;
        const width=Math.floor((p===1?80:125)*scale),height=Math.floor((p===1?39:245)*scale);
        const tile=await bitmap(page,scale,{x,y:top,width,height});
        for(let i=2;i<width-2;i+=3)for(let j=2;j<height-2;j+=3) {
          // Compare painted bodies, away from type and fine outlines.
          const v=(j+top)/scale%109;
          if(v<39||v>100) continue;
          const diff=error(tile(i,j),px(i+x,j+top));
          if(diff>4 && diff>maximum)row.worst={x:(i+x)/scale,y:(j+top)/scale,tile:tile(i,j),full:px(i+x,j+top)};
          if(diff>4) row.outliers=(row.outliers??0)+1;
          maximum=Math.max(maximum,diff);points++;
        }
      }
      results.push({...row,points,maximum});
      assert.ok(maximum<=4 && points>500,JSON.stringify(results.at(-1)));
    }
  }
  save('anchors',{name:colorFixture,hash:sha(bytes),results});
});
