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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
const { create } = await installed('growth.document.pptx/dist/format.js');
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
import {masterAction,makePair} from './check-pptx-master-inheritance.mjs';

const [root,dir]=process.argv.slice(2);
mkdirSync(dir,{recursive:true});
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={build:buildId(),sources:{},policies:[],samples:[],palette:[],cache:[]};
function load(file){
  const bytes=readFileSync(join(root,file));
  report.sources[file]=sha(bytes);
  return bytes;
}
function emit(file,data){
  writeFileSync(join(dir,file),data);
  return sha(readFileSync(join(dir,file)));
}
const save=()=>emit('report.json',JSON.stringify(report,null,2));
const requested={product:'local-slide-proof',version:'2',purpose:'display',platform:'macos',language:'zh-CN',fonts:'local'};
const fallback={...requested,product:'standard'};
const names=['arch07-input-b0d15b5a6861.pptx','pptx-40-master-colors-and-backgrounds.pptx'];
const scoped={target:{...requested},fit:'measured-steps',masterGraphics:'omit-decoration'};
const provider=create(undefined,undefined,undefined,scoped);
const ordinary=create();
scoped.target.version='changed-after-install';
scoped.masterGraphics='as-authored';
assert.throws(()=>create(undefined,undefined,undefined,{target:requested,fit:'invented'}),/规则/);
const other={...requested,version:'3'};
for(const [i,name] of names.entries()){
  const id='d'+i;
  const bytes=load(name);
  for(const engine of [provider,ordinary]) {
    await engine.open({id,name,bytes,cursor:0,cleanCursor:0,history:[]});
    if(!i)engine.get(id).native.apply({kind:'presentation.setShapeText',slideId:'256',shapeId:'3',
      paragraphs:[{runs:[{text:'1234567890'.repeat(4)+'1',fontSize:24,fontFamily:'Courier New'}]}]});
  }
  const d=provider.get(id).native, original=d.ast();
  const pages=i?[1,3]:[1];
  const outputs=[];
  for(const [index,[p,target]] of [[provider,fallback],[provider,requested],[provider,other],[ordinary,requested],[provider,fallback],[provider,requested]].entries()){
    const policy=await p.project(id,{view:'document-policy',target});
    if(i===0)report.policies.push(policy);
    const variant=target===requested&&p===provider;
    assert.deepEqual(policy.decisions.filter(v=>v.basis==='local').map(v=>v.rule),variant?['master-graphics','normal-autofit']:[]);
    const row={index,variant,pages:[]};
    for(const page of pages){
      const image=await p.project(id,{view:'pptx-agent-page',target,selector:{page,width:960}});
      const {metadata}=image;
      const png='rule-'+i+'-'+index+'-'+page+'.png';
      const hash=emit(png,image.bytes);
      assert.equal(hash,metadata.sha256);
      row.pages.push({page,png,hash,layout:metadata.layoutHash,drawings:metadata.drawingCount});
      if(!i){
        const response=await p.project(id,{view:'pptx-agent-ast',target,selector:{scope:'layout',page,shapeId:'3',detail:true}});
        const box=response.pptx.boxes.items[0];
        row.fit={scale:box.scale,lines:box.lines.map(x=>x.end),font:box.fonts[0].size};
        assert.equal(box.scale,variant ? .7 : .7699023437499999);
      }
    }
    outputs.push(row);
    report.samples.push({name,...row});
    assert.equal(d.ast(),original);
    save();
  }
  const drawings=n=>outputs[n].pages.map(({png,...properties})=>properties);
  for(const n of [2,3,4])assert.deepEqual(drawings(n),drawings(0));
  assert.notEqual(outputs[0].pages[0].hash,outputs[1].pages[0].hash);
  assert.equal(outputs[5].pages[0].hash,outputs[1].pages[0].hash);
  if(i){
    assert.equal(outputs[1].pages[0].drawings,outputs[0].pages[0].drawings-1);
    assert.equal(outputs[1].pages[1].hash,outputs[0].pages[1].hash);
    assert.equal(original.presentation.slides[0].inheritedElements.length,2);
  }
  await assert.rejects(provider.project(id,{view:'pptx-agent-page',selector:{page:1,omitMasterDecoration:true}}),/排版参数/);
  assert.equal(sha(d.serialize()),sha(ordinary.get(id).native.serialize()));
  for(const p of [provider,ordinary])p.close(id);
}

const common=row=>row.decisions.filter(d=>!['master-graphics','normal-autofit'].includes(d.rule));
for(const p of report.policies)assert.deepEqual(common(p),common(report.policies[0]));
console.log('isolated local rules');

const palette=open(names[1],load(names[1]));
const slideId='257',page=()=>palette.ast().presentation.slides[1];
palette.apply({kind:'presentation.duplicateShape',slideId,shapeId:'3',offsetX:1950000,offsetY:0});
palette.apply({kind:'presentation.setShapeStyle',slideId,shapeId:'5',fill:{color:'#1A63A7'}});
const pair=palette.serialize();
report.pair=emit('swatches.pptx',pair);
const command={kind:'presentation.setSlideMasterPalette',masterPartPath:page().master.partPath,colors:{accent1:'#779900'}};
async function swatches(d,tag,changed){
  const slide=d.ast().presentation.slides[1];
  const swatches=['3','5'].map(id=>slide.elements.find(e=>e.id===id));
  assert.equal(swatches[0].fill.scheme,'accent1');
  assert.equal(swatches[1].fill.scheme,undefined);
  const colors=swatches.map(s=>s.fill.color);
  assert.deepEqual(colors,[changed?'#779900':'#1A63A7','#1A63A7']);
  const image=d.preview({view:'pptx-agent-page',selector:{slideId,width:1200}});
  const {width,height}=image.metadata;
  const c=createCanvas(width,height).getContext('2d');
  c.drawImage(await loadImage(image.bytes),0,0);
  const real=swatches.map(({bounds:b})=>{
    const {width:w,height:h}=d.ast().presentation.slideSize;
    const pixels=c.getImageData(Math.round(width*(b.x+b.width/2)/w),Math.round(height*(b.y+b.height/2)/h),1,1);
    return '#'+Buffer.from(pixels.data).subarray(0,3).toString('hex').toUpperCase();
  });
  const png=tag+'.png',hash=emit(png,image.bytes);
  report.palette.push({tag,colors,real,png,hash});
  save();
  assert.deepEqual(real,colors);
}
await swatches(palette,'initial',false);
palette.apply(command);
await swatches(palette,'changed',true);
assert.ok(palette.undo());await swatches(palette,'undo',false);
assert.ok(palette.redo());await swatches(palette,'redo',true);
for(const archiveMode of ['incremental','full']){
  const file='palette-'+archiveMode+'.pptx';
  const digest=emit(file,palette.serialize({archiveMode}));
  const cold=open(file,readFileSync(join(dir,file)));
  await swatches(cold,archiveMode,true);
  Object.assign(report.palette.at(-1),{file,digest});
  cold.close();
}
palette.close();
console.log('scheme and local fills');

const file='pptx-17-master-layout-design.pptx';
load(file);
const bytes=makePair();
report.base=emit('master-pair.pptx',bytes);
const d=open(file,bytes);
function render(s){
  return s.ast().presentation.slides.map(slide=>{
    const before=s.pageCacheStats();
    const {bytes,metadata}=s.preview({view:'pptx-agent-page',selector:{slideId:slide.id,width:540}});
    assert.ok(!metadata.incomplete);
    return {slideId:slide.id,hash:sha(bytes),layout:metadata.layoutHash,
      resources:metadata.resources,fonts:metadata.fonts,hit:s.pageCacheStats().hits-before.hits};
  });
}
function round(name){
  const pages=render(d);
  const bytes=d.serialize({archiveMode:'full'}),file=name+'.pptx';
  const digest=emit(file,bytes);
  const cold=open(file,readFileSync(join(dir,file)));
  const fresh=render(cold);
  cold.close();
  report.cache.push({name,pages,file,digest,fresh});save();
  assert.deepEqual(pages.map(x=>({...x,hit:0})),fresh);
  return pages;
}
const initial=round('original');
assert.ok(render(d).every(x=>x.hit===1));
d.apply(masterAction(d,false));
const after=round('master-updated');
assert.deepEqual(after.filter(x=>x.hit).map(x=>x.slideId),['261']);
assert.notEqual(initial[0].hash,after[0].hash);
assert.ok(d.undo());
const back=round('returned');
assert.deepEqual(back.map(x=>x.hash),initial.map(x=>x.hash));
assert.ok(d.redo());
assert.deepEqual(round('redone').map(x=>x.hash),after.map(x=>x.hash));
d.close();
save();
console.log('seven-page cache and rebuilt scenes');
