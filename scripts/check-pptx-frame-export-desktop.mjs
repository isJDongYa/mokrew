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
import {createCanvas,loadImage} from '@napi-rs/canvas';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,existsSync,renameSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';

const file='pptx-55-audio-video-captions.pptx';
export const frameFixtures=[file];
const sha=b=>createHash('sha256').update(b).digest('hex');
const show='.office-slideshow[open]',stage=show+' .office-slideshow-stage';
const start='.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]';

export async function checkFrameExport(ctx) {
  const {host,activeDocument,resize,tree,openOffice,project,mouseClick,ui,evaluate,until,shot,savedChecklistSamples:out}=ctx;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const raw=readFileSync(path),source=open(file,raw);
  const state={file,source:sha(raw),build:sha(readFileSync(join(tree,'tree-lock.json'))),frames:[]};
  const id='256';
  source.apply({kind:'document.batch',commands:[
    {kind:'presentation.setMediaPlayback',slideId:id,shapeId:'90',playback:{autoplay:true,loop:true,muted:true}},
    {kind:'presentation.setShowProperties',selection:{kind:'all'},loop:false,useTimings:false,showAnimation:true},
    {kind:'presentation.setSlideTransition',slideId:id,transition:{type:'cut',advanceOnClick:true}},
    ...['2','3'].map(shapeId=>({kind:'presentation.addAnimation',slideId:id,shapeId,preset:'fade',durationMs:4000,trigger:'onClick'})),
  ]});
  assert.ok(source.undo());assert.ok(source.redo());
  writeFileSync(path,source.serialize());source.close();
  state.prepared=sha(readFileSync(path));writeFileSync(join(out,'authored.pptx'),readFileSync(path));
  await resize(1510,960);
  await openOffice(file,'.document-body .slide-surface[data-document-page="1"]:not([hidden])');
  const doc=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id:doc});
  const before=await status();
  const video=stage+' video',save=show+' button[aria-label="导出放映帧"]';
  await mouseClick(start);
  await until(()=>evaluate('Boolean('+ui(video)+'?.readyState>=2)'),'mount video on the first frame');
  const duration=await evaluate('(()=>{const v='+ui(video)+';v.pause();return v.duration})()');
  assert.ok(Number.isFinite(duration)&&duration>0);
  const settle=()=>evaluate('new Promise(ok=>requestAnimationFrame(()=>requestAnimationFrame(()=>ok(true))))');
  async function seek(position){
    await evaluate('(()=>{const v='+ui(video)+';v.currentTime='+position+';return true})()');
    await until(()=>evaluate('!'+ui(video)+'.seeking && '+ui(video)+'.readyState>=2'),'decode frame at '+position);
    await settle();
  }
  const click=async shape=>{
    const point=await evaluate('(()=>{const b='+ui(stage)+'.getBoundingClientRect();return {x:b.x+b.width*.17,y:b.y+b.height*.26}})()');
    for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',
      {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    const node=stage+' [data-presentation-shape="'+shape+'"]';
    await until(()=>evaluate('Boolean('+ui(node)+'?.getAnimations({subtree:true}).some(a=>a.effect.getTiming().duration===4000))'),'advance one on-click event');
    await evaluate('(()=>{for(const a of '+ui(node)+'.getAnimations({subtree:true}))if(a.effect.getTiming().duration===4000){a.pause();a.currentTime=1000}return true})()');
    await settle();
  };
  async function capture(tag){
    const frame=await evaluate(`(()=>{
      const stage=${ui(stage)},v=stage.querySelector('video');
      const b=stage.querySelector('.slide-surface').getBoundingClientRect(),r=v.getBoundingClientRect();
      const box=[(r.x-b.x)/b.width,(r.y-b.y)/b.height,r.width/b.width,r.height/b.height];
      const nodes=['2','3'].map(id=>stage.querySelector('[data-presentation-shape="'+id+'"]'));
      return {snapshot:stage.dataset.snapshot,slide:stage.dataset.slideId,time:v.currentTime,paused:v.paused,box,
        styles:nodes.map(n=>+getComputedStyle(n).opacity),
        events:nodes.flatMap(n=>n.getAnimations({subtree:true}).filter(a=>a.effect.getTiming().duration===4000).map(a=>a.currentTime))};
    })()`);
    assert.ok(frame.paused&&frame.slide===id);
    const name=join(out,'slide-1-frame.png'),saved=join(out,tag+'.png');
    await mouseClick(save);
    await until(()=>existsSync(name),'export '+tag+' to PNG');
    renameSync(name,saved);
    const bytes=readFileSync(saved),png=await loadImage(bytes);
    const {width:w,height:h}=png,canvas=createCanvas(w,h),context=canvas.getContext('2d');
    context.drawImage(png,0,0);
    const area=(x,y,width,height)=>sha(context.getImageData(Math.round(x*w),Math.round(y*h),Math.round(width*w),Math.round(height*h)).data);
    const result={tag,...frame,size:[w,h],image:sha(bytes),video:area(...frame.box),heading:area(.05,.1,.88,.10),line:area(.05,.205,.88,.07)};
    state.frames.push(result);
    writeFileSync(join(out,'frames.json'),JSON.stringify(state,null,2));
    return result;
  }
  await ctx.call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:out});
  try{
    await seek(duration*.15);
    const zero=await capture('no-click');
    await click('2');
    const one=await capture('one-click');
    const repeat=await capture('one-repeat');
    await click('3');
    const two=await capture('two-clicks');
    await seek(duration*.8);
    const late=await capture('video-later');
    assert.equal(new Set(state.frames.map(s=>s.snapshot)).size,1);
    assert.deepEqual(zero.styles,[0,0]);
    assert.ok(one.styles[0]>0&&one.styles[0]<1&&one.styles[1]===0);
    assert.ok(two.styles[0]===1&&two.styles[1]>0&&two.styles[1]<1);
    assert.ok([one,two].every(v=>v.events.includes(1000)));
    assert.equal(zero.time,one.time);assert.equal(one.time,two.time);
    assert.equal(zero.video,one.video);assert.equal(one.video,two.video);
    assert.notEqual(zero.heading,one.heading);assert.notEqual(one.line,two.line);
    assert.equal(one.image,repeat.image);
    assert.equal(two.heading,late.heading);assert.equal(two.line,late.line);
    assert.notEqual(two.video,late.video);
    await shot('fixed-clock-playback-export');
  } finally {await ctx.call('Page.setDownloadBehavior',{behavior:'default'})}
  await ctx.hit('exit the original slideshow',show+' button[aria-label="关闭"]');
  await until(()=>evaluate('!'+ui(stage)),'release presentation');
  const after=await status();
  for(const k of ['revision','dirty','undo','redo'])assert.deepEqual(after[k],before[k]);
  assert.equal(sha(readFileSync(path)),state.prepared);
  ctx.passed('PPTX event-specific playback frame export');
}
