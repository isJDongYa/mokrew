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
import { out, sample, sha, save } from './support/runtime.mjs';

const target={product:'standard',version:'1',purpose:'display',language:'zh-CN',platform:'macos',fonts:'local'};
let pauseDevice;
const app=create({context:async()=>{if(pauseDevice)await pauseDevice();return canvas}},fs,processes);
const report={build:sha(fs.readFileSync(treeLock)),maps:[],layers:[],sources:{}};
const open=async(name,bytes=sample(name))=>{
  report.sources[name]=sha(bytes);
  await app.open({id:name,name,path:join(out,name),bytes,history:[],cursor:0,cleanCursor:0});
  return app.get(name).native;
};
const view=(name,options)=>app.project(name,{view:'workbench',page:1,pageLimit:1,...options});
const tile=(name,scale,width,height,options={})=>app.project(name,{view:'pdf-display-tile',target,page:1,scale,
  tile:{x:0,y:0,width:width*scale,height:height*scale},...options});
const agent=(name,scope,options={})=>app.project(name,{view:'pdf-agent-ast',selector:{scope,page:1,...(scope==='page'?{}:{lastPage:1}),...options}});
const point=([a,b,c,d,e,f],[x,y])=>[a*x+c*y+e,b*x+d*y+f];
const near=(expected,current)=>assert.ok(expected.length===current.length&&
  expected.every((x,i)=>Math.abs(x-current[i])<1e-6),JSON.stringify({expected,current}));
const name='pdf-ui-visual-native-backgrounds-20261210.pdf';
const doc=await open(name);
const quad=[50,284,100,284,50,264,100,264];
const edit=command=>{
  const prior=doc.ast();
  assert.ok(doc.apply(command).changed);
  const changed=doc.ast();
  assert.notEqual(changed,prior);
  assert.ok(doc.undo());assert.equal(doc.ast(),prior);
  assert.ok(doc.redo());assert.equal(doc.ast(),changed);
};
edit({kind:'pdf.addTextMarkupAnnotation',pageNumber:1,markupType:'Highlight',quadPoints:quad,text:'Plain'});
async function inspect(id,angle,crop,phase){
  const [left,bottom,right,top]=crop;
  const project=([x,y])=>[[x-left,y-bottom],[y-bottom,right-x],[right-x,top-y],[top-y,x-left]][angle/90];
  const size=angle%180?[top-bottom,right-left]:[right-left,top-bottom];
  const preview=await view(id),paper=preview.pages[0];
  const text=await agent(id,'text',{glyphDetails:true});
  const annotations=await agent(id,'annotations');
  const objects=await agent(id,'objects');
  near(size,[paper.width,paper.height]);assert.equal(paper.rotation,angle);
  assert.equal(text.revision,preview.astRevision.revision);
  assert.equal(text.revision,annotations.revision);assert.equal(text.revision,objects.revision);
  const line=text.items.find(r=>r.text==='Plain '),glyph=line.glyphs[0];
  near(glyph.origin,project([50,264]));
  near(annotations.items[0].annotation.quadPoints,quad);near(paper.annotations[0].quadPoints,quad);
  const image=objects.items.find(v=>v.type==='image').rect;
  const [x1,y1]=project([32,152]),[x2,y2]=project([262,212]);
  near(image,[Math.min(x1,x2),Math.min(y1,y2),Math.max(x1,x2),Math.max(y1,y2)]);
  const coords=[[50,284],[100,284],[50,264],[100,264],[32,152],[262,212]];
  const samples=[];
  for(const scale of [1,1.5,2]){
    const result=await tile(id,scale,...size);
    assert.equal(result.revision,text.revision);
    const translated=coords.map(xy=>{
      const displayed=project(xy);
      const local=point(result.transforms.userToSurface,xy);
      near(local,[displayed[0]*scale,(size[1]-displayed[1])*scale]);
      near(point(result.transforms.surfaceToUser,local),xy);
      near(point(text.coverage[0].pageToUser,displayed),xy);
      return local;
    });
    samples.push({scale,translated,sha:sha(result.bytes),transforms:result.transforms});
  }
  const hit=await agent(id,'page',{point:project([52,274]),intent:'text'});
  assert.equal(hit.hit.selected,line.editTarget.nodeId);
  assert.ok(hit.hit.candidates.some(v=>v.kind==='annotation'));
  const record={id,phase,angle,crop,quad,glyph,image,hit:hit.hit,revision:text.revision,samples};
  report.maps.push(record);
  return record;
}
for(const angle of [0,90,180,270]){
  const crop=angle%180?[5,12,505,372]:[10,15,500,375];
  edit({operation:'setPageGeometry',pageNumber:1,rotation:angle,cropBox:crop});
  const stage=await inspect(name,angle,crop,'live');
  const file='mapped-'+angle+'.pdf';
  fs.writeFileSync(join(out,file),doc.serialize());
  await open(file,fs.readFileSync(join(out,file)));
  const saved=await inspect(file,angle,crop,'cold');
  assert.deepEqual(saved.samples,stage.samples);await app.close(file);
}
// Freeze the device after the old interpretation has completed, then change
// both geometry and content. Neither old pixels nor their matrix may escape.
const entered=Promise.withResolvers(),gate=Promise.withResolvers();
pauseDevice=async()=>{pauseDevice=undefined;entered.resolve();await gate.promise};
const old=await agent(name,'text',{glyphDetails:true});
const stale=tile(name,1.25,360,500);
await entered.promise;
const obsolete=assert.rejects(stale,/修订已变化/u);
const footer=old.items.find(v=>v.text==='Unchanged footer');
edit({operation:'replaceText',pageNumber:1,target:footer.editTarget,text:'New title'});
edit({operation:'setPageGeometry',pageNumber:1,rotation:0,cropBox:[10,15,500,375]});
const current=await tile(name,1.25,490,360,{tile:{x:0,y:0,width:612,height:450}});
gate.resolve();await obsolete;
const again=await tile(name,1.25,490,360,{tile:{x:0,y:0,width:612,height:450}});
assert.equal(again.cacheHit,true);assert.equal(sha(again.bytes),sha(current.bytes));
const changed=await agent(name,'text',{glyphDetails:true});
const line=changed.items.find(v=>v.text==='New title');
const hit=await agent(name,'page',{point:[line.x+1,line.y+1],intent:'text'});
assert.equal(hit.hit.selected,line.editTarget.nodeId);assert.equal(changed.revision,current.revision);
assert.equal(changed.revision,hit.revision);
assert.equal(changed.items.some(v=>v.text===footer.text),false);
report.delayed={prior:old.revision,revision:hit.revision,hit:hit.hit,latest:line.text,bitmap:sha(current.bytes),
  transforms:again.transforms,cached:again.cacheHit,outcome:'rejected'};
assert.equal(sha(sample(name)),report.sources[name]);
await app.close(name);

const layered='pdf-ui-118-hidden-visible-20261212-a9f3.pdf';
const base=await open(layered),root=base.ast(),state=base.state();
const layer=(await agent(layered,'layers')).items.find(v=>v.name==='Hidden notes');
assert.equal(layer.visible,false);
for(const show of [false,true,false]){
  const options=show?{layerVisibility:{[layer.id]:true}}:{};
  const result=await tile(layered,1,420,300,options);
  const page=(await view(layered,options)).pages[0];
  const texts=await agent(layered,'text',options);
  const item=page.textItems.find(t=>t.text==='HIDDEN-118');
  const ast=texts.items.find(t=>t.text==='HIDDEN-118');
  assert.equal(!!item,show);assert.equal(!!ast,show);
  if(item){assert.equal(ast.readOnly,true);near([item.x,item.y],[ast.x,ast.y]);}
  const hit=(await agent(layered,'page',{point:[121,159],intent:'text'})).hit;
  assert.equal(hit.selected,null);assert.deepEqual(hit.candidates,[]);
  const file='layer-'+report.layers.length+'.png';
  fs.writeFileSync(join(out,file),result.bytes);
  report.layers.push({show,file,sha:sha(result.bytes),hit,revision:result.revision,matched:ast?.text});
}
assert.equal(report.layers[0].sha,report.layers[2].sha);assert.notEqual(report.layers[0].sha,report.layers[1].sha);
assert.equal(base.ast(),root);assert.deepEqual(base.state(),state);assert.equal(sha(base.serialize()),report.sources[layered]);
// Unlike a temporary inspection, committing the layer's default must move
// the drawing and the ordinary hit target onto the same document revision.
report.committedLayers=[];
async function committedLayer(id,visible,label){
  const image=await tile(id,1,420,300);
  const text=await agent(id,'text');
  const item=text.items.find(v=>v.text==='HIDDEN-118');
  const target=await agent(id,'page',{point:[121,159],intent:'text'});
  assert.equal(target.revision,image.revision);assert.equal(target.revision,text.revision);
  assert.equal(Boolean(item),visible);
  assert.equal(target.hit.selected,visible?item.editTarget.nodeId:null);
  if(!visible)assert.deepEqual(target.hit.candidates,[]);
  const digest=sha(image.bytes);
  assert.equal(digest,report.layers[Number(visible)].sha);
  report.committedLayers.push({label,visible,revision:target.revision,selected:target.hit.selected,digest});
}
base.apply({kind:'pdf.setOptionalContentGroupVisibility',groupId:layer.id,visible:true});
await committedLayer(layered,true,'commit');
assert.ok(base.undo());assert.equal(base.ast(),root);
await committedLayer(layered,false,'undo');
assert.ok(base.redo());
await committedLayer(layered,true,'redo');
const savedLayer='layer-visible.pdf';
fs.writeFileSync(join(out,savedLayer),base.serialize(),{flag:'wx'});
await app.close(layered);
await open(savedLayer,fs.readFileSync(join(out,savedLayer)));
await committedLayer(savedLayer,true,'reopen');
await app.close(savedLayer);save('views',report);
console.log('Verified anchored markup, image and text in 24 maps, a stale request, and three optional-layer choices');
