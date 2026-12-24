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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { setup, save, engine } from './support/runtime.mjs';
const {pdfPageSurfaceTransforms:surface}=await engine('geometry/pdfPageGeometry');
const apply=([a,b,c,d,e,f],[x,y])=>[a*x+c*y+e,b*x+d*y+f];
const pair=(u,v)=>Math.max(Math.abs(u[0]-v[0]),Math.abs(u[1]-v[1]));
const files=[['pdf-47-viewport-physical-scale.pdf',[0,90,0]],['pdf-ui-negative-origin-quarter-turns-20261210.pdf',[180,270]]];

test('PDF-K-061 four real page rotations, crop origin, user units, rendered print and Vision pixel transforms',()=>setup(async ctx=>{
  const observations=[];
  for(const [file,rotations] of files) {
    const {id}=await ctx.open(file);
    for(const [index,rotation] of rotations.entries()) {
      const page=index+1;
      const text=await ctx.query(id,'text',{page,glyphDetails:true});
      const p=text.coverage[0];
      assert.equal(p.rotation,rotation);
      const [l,b,r,t]=p.cropBox;
      const unit=p.userUnit;
      const size=(rotation%180===0?[r-l,t-b]:[t-b,r-l]).map(n=>n*unit);
      assert.ok(pair(size,[p.width,p.height])<1e-6);
      const first=text.items.find(row=>row.sourceType==='native');
      assert.ok(first);
      const baseline=apply(p.pageToUser,[first.x,first.y]);
      const points=[[l,b],[r,b],[l,t],[r,t],[(l+r)/2,(t+b)/2],baseline];
      const project=([x,y])=>[[x-l,y-b],[y-b,r-x],[r-x,t-y],[t-y,x-l]][rotation/90].map(n=>n*unit);
      const print=(await ctx.send('document.preview',{id,page,print:true})).content.pages[0];
      assert.ok(pair([print.width,print.height],size)<1e-6);
      const same=print.textItems.find(i=>i.text===first.text);
      assert.ok(same);
      assert.ok(pair([same.x,same.y],project(baseline))<1e-6);
      const crops=[];
      for (const region of [undefined,[l+13.21,b+24.33,r-31.9,t-34.59]]) {
        const ocr=(await ctx.send('document.preview',{id,page,view:'ocr',languages:['en-US'],region})).content;
        const candidates=await ctx.query(id,'ocr-candidates',{page,candidateId:ocr.candidateId});
        const {details}=candidates;
        const {width,height,pixelTransform:pixel}=details;
        const [x0,y0,x1,y1]=details.region;
        assert.ok(width>8 && height>8);
        assert.deepEqual(details.userToPage,p.userToPage);
        assert.equal(details.rotation,rotation);
        assert.ok(pair(apply(pixel.pageToSurface,[x0,y1]),[0,0])<1e-6);
        assert.ok(pair(apply(pixel.pageToSurface,[x1,y0]),[width,height])<1e-6);
        let borderErrorPx=0;
        if(region){
          const a=project(region),c=project(region.slice(2));
          const low=apply(pixel.pageToSurface,[Math.min(a[0],c[0]),Math.max(a[1],c[1])]);
          const high=apply(pixel.pageToSurface,[Math.max(a[0],c[0]),Math.min(a[1],c[1])]);
          const padding=[...low,width-high[0],height-high[1]];
          assert.ok(padding.every(n=>n>=-1e-6 && n<=1+1e-6),JSON.stringify(padding));
          borderErrorPx=Math.max(...padding);
        }
        const transforms=[pixel,surface(p,print.width*4/3,print.height*4/3)];
        const error=points.reduce((worst,point)=>{
          const target=project(point);
          return Math.max(worst,pair(target,apply(p.userToPage,point)),pair(point,apply(p.pageToUser,target)),
            ...transforms.flatMap(m=>{
              const xy=apply(m.userToSurface,point);
              return [pair(xy,apply(m.pageToSurface,target)),pair(target,apply(m.surfaceToPage,xy)),pair(point,apply(m.surfaceToUser,xy))];
            }));
        },0);
        assert.ok(error<1e-6);
        crops.push({region,details,borderErrorPx,error,recognized:candidates.total});
      }
      observations.push({file,page,points,p,print:[print.width,print.height],crops});
    }
    await ctx.send('document.discard',{id});
  }
  assert.throws(()=>surface(observations[0].p,0,20),RangeError);
  assert.throws(()=>surface(observations[0].p,70,20,[1,2,1,3]),RangeError);
  save('coordinates',{observations});
}));
