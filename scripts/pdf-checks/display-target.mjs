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
import * as files from 'node:fs';
import * as processes from 'node:child_process';
import { join } from 'node:path';
const {create} = await installed('growth.document.pdf/dist/format.js');
import { transparencyFixture, transparencyProbes, assertTransparencyPixels } from '../pdf-transparency-fixture.mjs';
import { read, out, sample, sha, save } from './support/runtime.mjs';
const build=sha(files.readFileSync(treeLock));
const display={product:'desktop-pdf',version:'12.1.29182',platform:'macos',language:'zh-CN',fonts:'local',purpose:'display'};
const standard={...display,product:'standard'};
let onDevice;
const driver=create({context:async()=>{if(onDevice)await onDevice();return canvas}},files,processes);
const open=async name=>{
  const data=sample(name);
  await driver.open({id:name,name,path:join(out,name),bytes:data,history:[],cursor:0,cleanCursor:0});
  return driver.get(name).native;
};
const raster=(id,target,tile,scale=1,page=1,signal)=>driver.project(id,{view:'pdf-display-tile',target,page,scale,tile},signal);
function point([a,b,c,d,e,f],[x,y]){return [a*x+c*y+e,b*x+d*y+f]}
async function image(result){
  const decoded=await canvas.loadImage(Buffer.from(result.bytes));
  const surface=canvas.createCanvas(decoded.width,decoded.height),ctx=surface.getContext('2d');
  ctx.drawImage(decoded,0,0);return surface;
}
const name='arch07-R417-6664a25f.pdf';
const doc=await open(name);
const command=(text)=>({operation:'replaceText',pageNumber:1,target:read(doc.ast(),{scope:'text',page:1}).items[0].editTarget,text});
doc.apply(command('ALPHA 419'));
assert.ok(doc.undo()&&doc.redo());
const ast=doc.ast(),state=doc.state(),ordinary=doc.serialize();
const report={name,build,source:sha(sample(name)),ordinary:sha(ordinary),revision:ast.revision,probes:[],policy:[],seams:[]};
const area={x:71,y:128,width:412,height:136};
const policy=target=>driver.project(name,{view:'document-policy',target});
for(const t of [standard,display,{...display,version:'future'},{...display,purpose:'print'}]){
  const v=await policy(t);report.policy.push(v);
  assert.equal(v.decisions.find(r=>r.rule==='appearance').behavior,t.purpose==='print'?'print-flags':'view-flags');
  assert.ok(v.decisions.some(r=>r.rule==='embedded-font'&&r.basis==='document'));
  assert.ok(v.decisions.some(r=>r.rule==='transparency'&&r.basis==='document'));
}
const slot=target=>raster(name,target,area,1.5);
for(const [t,hit]of [[standard,false],[standard,true],[display,false],[display,true],[standard,false],
    [{...display,fonts:'local-v2'},false],[{...display,version:'future'},false]]){
  const res=await slot(t);
  assert.equal(res.cacheHit,hit);
  assert.equal(res.revision,ast.revision);
  assert.equal(res.composition,'tile');
  const pixel=point(res.transforms.userToSurface,[68,585]);
  assert.deepEqual(pixel,[31,74.5]);
  assert.deepEqual(point(res.transforms.surfaceToUser,pixel),[68,585]);
  const decoded=await image(res);
  assert.equal(decoded.width,area.width);
  assert.ok(decoded.getContext('2d').getImageData(0,0,area.width,area.height).data.some(v=>v===0));
  const data={target:t,hit,sha:sha(res.bytes),bitmap:res.bitmap,transforms:res.transforms,pixel};
  if(!report.probes.length)files.writeFileSync(join(out,'title.png'),res.bytes);
  else assert.equal(data.sha,report.probes[0].sha);
  report.probes.push(data);
  res.bytes.fill(0);res.transforms.userToSurface.fill(0);
  assert.equal(doc.ast(),ast);assert.deepEqual(doc.state(),state);
}
function delayed(){
  const entered=Promise.withResolvers(),release=Promise.withResolvers();
  onDevice=async()=>{onDevice=undefined;entered.resolve();await release.promise};
  return {ready:entered.promise,done:release.resolve};
}
let delay=delayed();
const slow=slot(standard);await delay.ready;
const current=await slot(display);
delay.done();
assert.equal(sha((await slow).bytes),sha(current.bytes));
assert.equal((await slot(display)).cacheHit,true);
const stop=new AbortController();stop.abort();
await assert.rejects(raster(name,display,area,1.5,1,stop.signal),{name:'AbortError'});
await assert.rejects(raster(name,display,{...area,x:-1}));
await assert.rejects(raster(name,display,{...area,width:1200}));
await assert.rejects(slot({...display,purpose:'compatible-copy'}));
assert.equal(sha(doc.serialize()),sha(ordinary));
files.writeFileSync(join(out,'ordinary.pdf'),ordinary);
delay=delayed();
const stale=slot(standard);
await delay.ready;
doc.apply(command('ALPHA 418'));
delay.done();await assert.rejects(stale,/修订已变化/u);
const fresh=await slot(display);
assert.equal(fresh.cacheHit,false);assert.notEqual(sha(fresh.bytes),report.probes[0].sha);
report.fresh={revision:fresh.revision,sha:sha(fresh.bytes)};
assert.ok(doc.undo());assert.equal(sha(doc.serialize()),sha(ordinary));
await driver.close(name);
const doc2=await open(transparencyFixture),root=doc2.ast(),before=doc2.state();
report.transparency={name:transparencyFixture,original:sha(sample(transparencyFixture))};
for(const scale of [1,2]){
  const width=528*scale,height=365*scale,x=308*scale;
  const section=(left,w)=>raster(transparencyFixture,display,{x:left,y:0,width:w,height},scale);
  const whole=await section(0,width),left=await section(0,x),right=await section(x,width-x);
  const full=await image(whole);
  const merged=canvas.createCanvas(width,height),ctx=merged.getContext('2d');
  for(const [i,part]of [whole,left,right].entries()){
    assert.equal(part.composition,'page');
    files.writeFileSync(join(out,'split-'+scale+'-'+i+'.png'),part.bytes);
    if(i>0)ctx.drawImage(await image(part),part.extent.x,0);
  }
  const stitched=ctx.getImageData(0,0,width,height).data;
  assert.deepEqual(stitched,full.getContext('2d').getImageData(0,0,width,height).data);
  const pixel=(x,y)=>[...ctx.getImageData(x*scale,y*scale,1,1).data];
  assertTransparencyPixels(pixel,'reassembled '+scale);
  assert.deepEqual(point(right.transforms.surfaceToUser,[0,0]),[308,365]);
  report.seams.push({scale,width,height,x,pixels:sha(stitched),whole:sha(whole.bytes),left:sha(left.bytes),right:sha(right.bytes),
    probes:transparencyProbes.map(p=>({...p,actual:pixel(p.x,p.y)}))});
  assert.equal(doc2.ast(),root);assert.deepEqual(doc2.state(),before);
}
assert.equal(sha(doc2.serialize()),report.transparency.original);
await driver.close(transparencyFixture);
save('display',report);
console.log('Verified target switch, stale and cancelled requests, alpha and transparency seams at 1x and 2x');
