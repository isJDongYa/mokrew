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
import { installed, treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { canvas } from './support/raster.mjs';
import * as fs from 'node:fs';
import * as processes from 'node:child_process';
import { join } from 'node:path';
const {create} = await installed('growth.document.pdf/dist/format.js');
import { read, out, sample, sha, save } from './support/runtime.mjs';

const name='arch07-input-62a98455f55e.pdf';
const bytes=sample(name);
const target={product:'standard',version:'1',purpose:'display',language:'zh-CN',platform:'macos',fonts:'local'};
const driver=create({context:async()=>canvas},fs,processes);
const report={name,original:sha(bytes),build:sha(fs.readFileSync(treeLock)),runs:[]};
const point=([a,b,c,d,e,f],[x,y])=>[a*x+c*y+e,b*x+d*y+f];
const id='page';
await driver.open({id,name,path:join(out,name),bytes,history:[],cursor:0,cleanCursor:0});
const doc=driver.get(id).native;
const line={operation:'addVectorShape',shape:'line',pageNumber:1,x:208.375,y:273.625,width:228.25,height:18.125,
  strokeWidth:.65,strokeColor:[.1,.25,.5]};
doc.apply(line);
assert.ok(doc.undo());assert.equal(sha(doc.serialize()),sha(bytes));assert.ok(doc.redo());
async function pixels(png){
  const img=await canvas.loadImage(Buffer.from(png));
  const ctx=canvas.createCanvas(img.width,img.height).getContext('2d');
  ctx.drawImage(img,0,0);
  return ctx.getImageData(0,0,img.width,img.height).data;
}
async function run(rotation,scale){
  const ast=doc.ast(),state=doc.state();
  const text=read(ast,{scope:'text',page:1,glyphDetails:true}).items.find(r=>r.text==='Path 18');
  const glyph=text.glyphs[0];
  const probe=glyph.widthEnd.map((v,i)=>(v+glyph.emTop[i])/2);
  const request=()=>read(ast,{scope:'page',page:1,point:probe,intent:'text'}).hit;
  const before=request();
  assert.equal(before.selected,text.editTarget.nodeId);
  const [width,height]=(rotation?[720,600]:[600,720]).map(v=>v*scale);
  const deliver=async(x,y,w,h)=>{
    const result=await driver.project(id,{view:'pdf-display-tile',target,page:1,scale,tile:{x,y,width:w,height:h}});
    assert.equal(result.revision,ast.revision);
    assert.deepEqual(result.bitmap,{width,height});
    return result;
  };
  const full=await deliver(0,0,width,height);
  const expected=await pixels(full.bytes);
  const file='page-'+rotation+'-'+scale+'.png';fs.writeFileSync(join(out,file),full.bytes);
  const {userToSurface,surfaceToUser}=full.transforms;
  const pivot=point(userToSurface,probe);
  const joint=point(userToSurface,[line.x+line.width/2,line.y+line.height/2]);
  const x=Math.round(rotation?joint[0]:pivot[0]);
  const y=Math.round(rotation?pivot[1]:joint[1]);
  const restored=new Uint8ClampedArray(expected.length),parts=[];
  const xs=[0,x,width],ys=[0,y,height];
  for(let j=0;j<2;j++)for(let i=0;i<2;i++){
    const left=xs[i],top=ys[j],w=xs[i+1]-left,h=ys[j+1]-top;
    const part=await deliver(left,top,w,h);
    const raw=await pixels(part.bytes);
    const local=point(part.transforms.userToSurface,probe);
    assert.ok(Math.hypot(local[0]+left-pivot[0],local[1]+top-pivot[1])<1e-6);
    const mapped=point(part.transforms.surfaceToUser,local);
    assert.ok(Math.hypot(mapped[0]-probe[0],mapped[1]-probe[1])<1e-6);
    parts.push({sha:sha(raw),extent:part.extent,composition:part.composition,transforms:part.transforms});
    for(let row=0;row<h;row++){
      restored.set(raw.subarray(row*w*4,(row+1)*w*4),((top+row)*width+left)*4);
    }
  }
  const delta={count:0,seam:0,newInk:0,missingInk:0,max:0,first:null};
  const noise=(r,i)=>Math.max(0,255-Math.min(r[i],r[i+1],r[i+2]));
  for(let i=0;i<restored.length;i+=4){
    const dx=i/4%width,dy=Math.floor(i/4/width);
    const error=Math.max(...[0,1,2,3].map(t=>Math.abs(restored[i+t]-expected[i+t])));
    if(!error)continue;
    if(!delta.first)delta.first=[dx,dy,error];
    delta.count++;
    if(Math.abs(dx-x)<2||Math.abs(dy-y)<2)delta.seam++;
    if(noise(expected,i)===0)delta.newInk++;
    if(noise(restored,i)===0)delta.missingInk++;
    delta.max=Math.max(delta.max,error);
  }
  assert.deepEqual(request(),before);assert.equal(doc.ast(),ast);assert.deepEqual(doc.state(),state);
  console.log('tile',rotation,scale,x,y,JSON.stringify(delta));
  report.runs.push({rotation,scale,width,height,file,revision:ast.revision,probe,glyph,source:text.sourceCodes[0],before,x,y,
    transforms:{userToSurface,surfaceToUser},pivot,joint,sha:sha(expected),tiles:sha(restored),parts,delta});
}
for(const rotation of [0,90]){
  if(rotation)doc.apply({operation:'setPageGeometry',pageNumber:1,rotation});
  for(const scale of [1,1.25,2])await run(rotation,scale);
}
const saved=doc.serialize();fs.writeFileSync(join(out,'native.pdf'),saved);
report.saved=sha(saved);save('tiles',report);
await driver.close(id);
assert.equal(sha(sample(name)),report.original);
for(const result of report.runs)assert.equal(result.sha,result.tiles);
