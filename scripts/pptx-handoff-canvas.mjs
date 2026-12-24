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
// The native control and the UI consume only common test inputs. The control
// independently computes the pressure outline and the stroke's page envelope.
import {execFileSync} from 'node:child_process';
import {mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {createRequire} from 'node:module';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import assert from 'node:assert/strict';

export const penInput=step=>[[8,7,.27],[10,10,.89],[12,6,.4]].map(([u,v,p])=>[u/32,(v+(step?4:0))/32,p]);

async function raster(request){
  const root=mkdtempSync(join(process.env.MOKREW_HANDOFF_CANVAS,'offscreen-'));
  try{
    writeFileSync(join(root,'request.json'),JSON.stringify(request));
    execFileSync(createRequire(import.meta.url)('electron'),['--headless','--disable-gpu','--user-data-dir='+root,
      fileURLToPath(new URL('pptx-handoff-canvas.cjs',import.meta.url))],{timeout:22000,stdio:'inherit'});
    const bytes=readFileSync(join(root,'png'));
    const decoded=await loadImage(bytes);
    const {width,height}=request;
    assert.deepEqual([decoded.width,decoded.height],[width,height]);
    const ctx=createCanvas(width,height).getContext('2d');ctx.drawImage(decoded,0,0);
    const pixels=ctx.getImageData(0,0,width,height).data;
    let count=0,matched=0,top=height,left=width,bottom=0,right=0;
    const color=request.path?[213,77,40]:[34,68,102];
    for(let j=0;j<pixels.length;j+=4){
      if(!pixels[j+3])continue;
      count++;
      if(pixels[j+3]===255&&color.every((v,i)=>pixels[j+i]===v))matched++;
      const x=(j/4)%width,y=Math.floor(j/4/width);
      top=Math.min(top,y);left=Math.min(left,x);bottom=Math.max(bottom,y);right=Math.max(right,x);
    }
    assert.ok(count>500&&count<width*height&&left>0&&top>0&&right<width-1&&bottom<height-1);
    assert.ok((right-left)>width*.6&&(bottom-top)>height*.6);
    if(request.path||width===576)assert.ok(matched>=200,'brush or fill must be painted with the chosen color');
    return bytes.toString('base64');
  }finally{rmSync(root,{force:true,recursive:true})}
}

export async function iconPng(svg,fill){
  const text=svg.toString('utf8');
  if(fill){
    const ids=[...text.matchAll(/<[^>]*\bid="([^"]+)"[^>]*fill:#224466 !important;[^>]*>/gu)].map(match=>match[1]);
    assert.deepEqual(ids,['case','meter','ready','latch','upper-bolt','lower-bolt']);
    assert.match(text,/fill:none !important/u);
  }else assert.match(text,/width="224" height="160"/u);
  return raster({svg:svg.toString('base64'),width:fill?576:448,height:fill?352:320});
}

export async function penControl(size,step){
  const raw=penInput(step).map(([x,y,pressure])=>({x:x*size.width,y:y*size.height,pressure}));
  const outer=30480; // 3pt width with 0.8 widths on either side
  const x=raw[0].x-outer,y=raw[2].y-outer,width=raw[2].x-x+outer,height=raw[1].y-y+outer;
  const bounds={x,y,width,height};
  const points=raw.map(v=>({x:(v.x-x)/width,y:(v.y-y)/height,pressure:v.pressure}));
  const w=Math.ceil(width/4700),h=Math.ceil(height/4700);
  const samples=points.map(p=>[p.x*w,p.y*h,38100/9400*(.35+.65*p.pressure)]);
  const n=v=>v.toFixed(4),pt=(x,y)=>n(x)+' '+n(y);
  // Each contact contributes a round disc, joined to its neighbor by a
  // quadrilateral tangent to the centerline at each end.
  const pieces=[];
  for(const [j,[x,y,r]] of samples.entries()){
    const arc=' A '+pt(r,r)+' 0 1 1 ';
    pieces.push('M '+pt(x+r,y)+arc+pt(x-r,y)+arc+pt(x+r,y)+' Z');
    const next=samples[j+1];if(!next)break;
    const angle=Math.atan2(next[1]-y,next[0]-x);
    const side=([a,b,c],sign)=>pt(a-sign*c*Math.sin(angle),b+sign*c*Math.cos(angle));
    pieces.push('M '+[side(samples[j],1),side(samples[j],-1),side(next,-1),side(next,1)].join(' L ')+' Z');
  }
  return {bounds,points,color:'#D54D28',width:3,previewBase64:await raster({path:pieces.join(' '),width:w,height:h})};
}
