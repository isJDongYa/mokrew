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
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const file = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
export const pptxPlaybackCoreFixtures = [file];
const stage = '.office-slideshow[open] .office-slideshow-stage';
const next = '.office-slideshow[open] button[aria-label="下一页"]';
const show = id => stage+' [data-presentation-shape="'+id+'"]';

export async function checkPptxPlaybackCoreDesktop(context) {
  const {openOffice,project,tree,call,evaluate,mouseClick,ui,until,resize,shot,passed,
    host,activeDocument,savedChecklistSamples} = context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path = join(project,file);
  const session = open(path,readFileSync(path));
  const target = {slideId:'256',shapeId:'7'};
  const lines = ['Gate','Switch','','Relay'];
  const levels = [0,1,0,2];
  const add = (shapeId,preset,trigger,extra) => session.apply({kind:'presentation.addAnimation',
    slideId:'256',shapeId,preset,trigger,durationMs:500,...extra});
  try {
    add('5','fade','onClick',{durationMs:1200,delayMs:100});
    add('4','change-fill-color','withPrevious',{durationMs:800,color:'#215FAA'});
    add('6','fade-out','afterPrevious',{durationMs:450,delayMs:250,repeatTimes:2});
    add('7','appear','onClick',{paragraphBuild:'p',durationMs:20});
    for (const [triggerShapeId,durationMs] of [['4',670],['7',890]]) {
      add('5','motion-path','shapeClick',{triggerShapeId,durationMs});
    }
    const old = session.ast().presentation.slides[0].elements.find(s=>s.id === '7').textBody.paragraphs;
    assert.equal(old.length,2);
    const update = {kind:'presentation.setShapeText',...target,paragraphs:lines.map((text,i)=>({
      level:levels[i],runs:text ? [{text}] : [],...(text ? {bullet:{kind:'number',type:'arabicPeriod'}} : {}),
    }))};
    session.apply(update);
    const selected = () => session.ast().presentation.slides[0].elements.find(s=>s.id === '7').textBody.paragraphs;
    assert.deepEqual(selected().map(p=>p.level),levels);
    session.undo();
    assert.deepEqual(selected(),old);
    session.redo();
    assert.deepEqual(selected().map(p=>p.text),lines);
    const check = await session.validateSchema({part:'ppt/slides/slide1.xml'});
    assert.equal(check.invalidParts,0,JSON.stringify(check.issues));
    writeFileSync(path,session.serialize());
  } finally { session.close() }

  await resize(1536,944);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,'.document-body .slide-surface[data-document-page="1"]');
  const id = await activeDocument();
  const preview = async selector => (await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector})).content.pptx;
  const {schedule,animations} = await preview({scope:'timing',slideId:'256',detail:true});
  const {paragraphs} = await preview({scope:'text',...target,detail:true});
  assert.deepEqual(paragraphs.items.map(p=>p.text),lines);
  assert.deepEqual(paragraphs.items.map(p=>p.level),levels);
  assert.equal(animations.items.find(a=>a.targetShapeId==='7').paragraphBuild,'p');
  assert.deepEqual(schedule.items.filter(r=>r.shapeId==='7').map(r=>[r.paragraph,r.branch]),lines.map((_,i)=>[i,'click:'+(i+2)]));
  assert.deepEqual(schedule.items.slice(0,3).map(r=>[r.branch,r.start,r.end]),[
    ['click:1',100,1300],['click:1',100,900],['click:1',1150,2050]]);
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  await until(()=>evaluate('Boolean('+ui(show('7'))+')'),'show mixed paragraphs');
  const state = () => evaluate(`(() => {
    const root=${ui(stage)};
    const shape=id=>root.querySelector('[data-presentation-shape="'+id+'"]');
    const opacity=target=>+getComputedStyle(target).opacity;
    return {slide:root.dataset.slideId,entry:opacity(shape(5)),exit:opacity(shape(6)),
      blocks:[...shape(7).querySelectorAll('.slide-text-paragraph')].map(opacity),
      animations:root.getAnimations({subtree:true}).filter(a=>a.effect.target.closest('[data-presentation-shape]')).map(a=>{
        const {delay,duration,iterations}=a.effect.getTiming();
        return {shape:a.effect.target.closest('[data-presentation-shape]').dataset.presentationShape,
          delay,duration,iterations,state:a.playState};
      })};
  })()`);
  const source = await state();
  assert.deepEqual([source.slide,source.entry,source.exit,source.blocks],['256',0,1,[0,0,0,0]]);
  assert.deepEqual(source.animations,[]);
  const point = await evaluate(`(() => {const rect=${ui(stage+' .slide-surface')}.getBoundingClientRect();
    return {x:rect.x+7,y:rect.y+7};})()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',clickCount:1});
  const played = await until(async()=>{const shot=await state();return shot.animations.length===3 && shot},'start only the first click group');
  const timings = played.animations.map(a=>[a.shape,a.delay,a.duration,a.iterations]).sort();
  assert.deepEqual(timings,[['4',100,800,1],['5',100,1200,1],['6',1150,450,2]]);
  // Freeze the actual animations at the same clock value. A subsequent real
  // next-step action must apply the final state even with a delayed exit.
  const seek = ms => evaluate(`(() => {
    for(const a of ${ui(stage)}.getAnimations({subtree:true})){a.pause();a.currentTime=${ms}}
    return true;
  })()`);
  await seek(0);
  const first = await state();
  assert.deepEqual([first.entry,first.exit],[0,1]);
  await seek(2050);
  const last = await state();
  assert.deepEqual([last.entry,last.exit],[1,0]);
  await seek(420);
  const partial = await state();
  assert.ok(partial.entry > 0 && partial.entry < 1 && partial.exit === 1);
  const reveals = [];
  for (let i=0;i<lines.length;i++) {
    await mouseClick(next);
    const frame = await until(async()=>{const shot=await state();return shot.blocks[i]===1 && shot},'reveal paragraph '+i);
    assert.deepEqual(frame.blocks,lines.map((_,index)=>+(index<=i)));
    assert.deepEqual([frame.entry,frame.exit],[1,0]);
    reveals.push(frame);
  }
  const triggers = [];
  for(const [key,expected] of [['4',[670]],['7',[670,890]]]) {
    await mouseClick(show(key));
    const clicked = await state();
    assert.equal(clicked.slide,'256');
    assert.deepEqual(clicked.animations.filter(a=>a.shape==='5'&&a.duration!==1200).map(a=>a.duration).sort(),expected);
    triggers.push(clicked);
  }
  await shot('pptx-playback-paragraphs-and-shared-target');
  await mouseClick(next);
  await until(()=>evaluate(ui(stage)+'.dataset.slideId==="257"'),'advance to another slide with shape 4');
  assert.equal(await evaluate(ui(show('4'))+'.classList.contains("office-slide-link")'),false);
  await mouseClick(show('4'));
  const unrelated = await evaluate(`(() => {
    const node=${ui(stage)};
    return node ? {slide:node.dataset.slideId,durations:node.getAnimations({subtree:true}).map(a=>a.effect.getTiming().duration)} : {slide:null,durations:[]};
  })()`);
  assert.notEqual(unrelated.slide,'257');
  assert.ok(unrelated.durations.every(ms=>![670,890].includes(ms)));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'playback-core.json'),JSON.stringify({
      file,lines,levels,schedule:schedule.items,source,played,first,last,partial,reveals,triggers,unrelated,
    },null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'playback-core.pptx'),readFileSync(path));
  }
  passed('PL-18','PL-19','PL-20');
}

const vendor = 'ms-pptx-media-animation-attributes.pptx';
export const pptxBookmarkClockFixtures = ['regressions/xsd-vendor-transitions/'+vendor];

export async function checkPptxBookmarkClockDesktop(context) {
  const {openOffice,project,tree,call,evaluate,mouseClick,ui,until,resize,shot,passed,
    host,activeDocument,savedChecklistSamples} = context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path = join(project,vendor);
  const session = open(path,readFileSync(path));
  const source = session.ast().presentation.slides[0];
  const before = source.elements.find(s=>s.id==='90');
  const trims = [before.mediaTrim,{startMs:580,endMs:2120},{startMs:180,endMs:2860}];
  try {
    for (const [index,trim] of trims.entries()) {
      if (!index) continue;
      session.apply({kind:'presentation.duplicateSlide',slideId:source.id,position:index,name:'Clip '+index});
      const slideId = session.ast().presentation.slides[index].id;
      const cmd = {kind:'presentation.setMediaTrim',slideId,shapeId:'90',trim};
      session.apply(cmd);
      const current = () => session.ast().presentation.slides[index].elements.find(e=>e.id==='90');
      assert.deepEqual(current().mediaTrim,trim);
      session.undo();
      assert.deepEqual(current().mediaTrim,before.mediaTrim);
      session.redo();
      assert.deepEqual(current().mediaBookmarks,before.mediaBookmarks);
      assert.deepEqual(current().mediaTrim,trim);
    }
    writeFileSync(path,session.serialize());
  } finally { session.close() }
  await resize(1600,984);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(vendor,'.document-body .slide-surface[data-document-page="1"]');
  const id = await activeDocument();
  const slides = (await host.runtime.dispatch('document.preview',{id})).content.presentation.slides;
  for (const [i,trim] of trims.entries()) {
    const slide = slides[i];
    const video = slide.elements.find(e=>e.id==='90');
    assert.deepEqual(video.mediaTrim,trim);
    assert.deepEqual(video.mediaBookmarks,before.mediaBookmarks);
    assert.equal(video.mediaBookmarks[0].timeMs,420);
    assert.deepEqual(slide.animations[0].mediaBookmarkTrigger,{mediaShapeId:'90',bookmarkName:'At gate'});
  }
  await evaluate(`(() => {
    window.clockTrace=[];
    const original=Element.prototype.animate;
    Element.prototype.animate=function(frames,timing) {
      const output=original.call(this,frames,timing);
      const stage=this.closest('.office-slideshow-stage');
      if (stage && this.dataset.presentationShape==='2' && timing.duration===800) {
        const media=stage.querySelector('video');
        window.clockTrace.push({slideId:stage.dataset.slideId,target:this.dataset.presentationShape,
          mediaId:media.closest('[data-presentation-shape]').dataset.presentationShape,time:media.currentTime,width:media.videoWidth});
      }
      return output;
    };
  })()`);
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const player = show('90')+' video';
  const startSlide = async i => {
    await until(()=>evaluate(ui(stage)+'?.dataset.slideId === '+JSON.stringify(slides[i].id)),'start slide '+slides[i].id);
    await mouseClick(show('90')+' .office-slide-play');
    await until(()=>evaluate(ui(player)+'?.videoWidth>0 && !'+ui(player)+'.paused'),'decode video 90');
  };
  await startSlide(0);
  const reached = async count => {
    const row=await until(()=>evaluate('window.clockTrace['+(count-1)+']'),'observe media bookmark '+count);
    assert.equal(row.slideId,slides[0].id);
    assert.equal(row.target,'2');
    assert.equal(row.mediaId,'90');
    assert.equal(row.width,320);
    assert.ok(row.time>=.418 && row.time<.565,JSON.stringify(row));
  };
  await reached(1);
  await evaluate(ui(player)+'.pause()');
  await call('DOM.enable');
  const {nodes}=await call('DOM.getFlattenedDocument',{depth:-1,pierce:true});
  const slider = nodes.find(n=>n.nodeName==='INPUT' && n.attributes.includes('-webkit-media-controls-timeline'));
  assert.ok(slider,'use the actual Chromium player time bar');
  const {model:{content}} = await call('DOM.getBoxModel',{nodeId:slider.nodeId});
  const moment = () => evaluate(ui(player)+'.currentTime');
  const duration = await evaluate(ui(player)+'.duration');
  assert.equal(duration,3.2);
  const trace = () => evaluate('window.clockTrace');
  const scrubs = [];
  const drag = async seconds => {
    const from = await moment();
    const position = t => content[0]+6+(content[2]-content[0]-12)*t/duration;
    const move = (type,x) => call('Input.dispatchMouseEvent',{type,x,y:(content[1]+content[5])/2,
      button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await move('mousePressed',position(from));
    for(let i=1;i<=5;i++) await move('mouseMoved',position(from+(seconds-from)*i/5));
    await move('mouseReleased',position(seconds));
    await until(()=>evaluate('!'+ui(player)+'.seeking && '+ui(player)+'.paused'),'seek while paused');
    const time = await moment();
    scrubs.push({from,to:time,count:(await trace()).length});
    assert.ok(Math.abs(seconds-time)<.07,JSON.stringify(scrubs));
  };
  await drag(.29);
  await drag(.76);
  await evaluate(ui(player)+'.play().then(()=>true)');
  await until(async()=>await moment()>=.86,'resume after skipping the mark');
  await evaluate(ui(player)+'.pause()');
  assert.equal((await trace()).length,1);
  await drag(.29);
  await evaluate(ui(player)+'.play().then(()=>true)');
  await reached(2);
  await evaluate(ui(player)+'.pause()');
  await shot('pptx-bookmark-after-replay');
  assert.equal((await trace()).length,2,JSON.stringify(await trace()));
  const clips = [];
  for (const i of [1,2]) {
    await mouseClick(next);
    await startSlide(i);
    const sample = await until(()=>evaluate(`(() => {
      const p=${ui(player)};
      if (p.paused || p.seeking || p.currentTime<${trims[i].startMs/1000} || !p.videoWidth) return;
      return {time:p.currentTime,duration:p.duration,width:p.videoWidth};
    })()`),'play the trimmed media on slide '+slides[i].id);
    await until(()=>evaluate(ui(player)+'.paused && !'+ui(player)+'.seeking'),'end of trimmed clip '+i);
    const start = trims[i].startMs/1000, end=sample.duration-trims[i].endMs/1000;
    assert.ok(.42 < start || .42 > end);
    assert.equal((await trace()).length,2,JSON.stringify(await trace()));
    clips.push({slideId:slides[i].id,start,end,mark:.42,sample,count:2});
  }
  await mouseClick('.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'bookmark-clock.json'),JSON.stringify({
      file:vendor,marks:before.mediaBookmarks,trims,scrubs,triggers:await trace(),clips,
    },null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'bookmark-clock.pptx'),readFileSync(path));
  }
  passed('PL-21');
}

export async function checkPptxPlaybackStatesDesktop(context) {
  const {openOffice,project,tree,call,evaluate,mouseClick,ui,until,resize,shot,passed,savedChecklistSamples} = context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path = join(project,file);
  const session = open(path,readFileSync(path));
  const add = (shapeId,preset,trigger,extra) => session.apply({kind:'presentation.addAnimation',
    slideId:'256',shapeId,preset,trigger,durationMs:800,...extra});
  try {
    add('5','wipe','onClick');
    add('4','change-fill-color','withPrevious',{color:'#215FAA',autoReverse:true,repeatTimes:2,delayMs:120,durationMs:300});
    add('5','fade-out','onClick');
    const check = await session.validateSchema({part:'ppt/slides/slide1.xml'});
    assert.equal(check.invalidParts,0,JSON.stringify(check.issues));
    writeFileSync(path,session.serialize());
  } finally {session.close()}
  await resize(1536,944);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,'.document-body .slide-surface[data-document-page="1"]');
  const play = async () => {
    await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
    await until(()=>evaluate('Boolean('+ui(show('5'))+')'),'show the first page');
  };
  const stop = async () => {
    await mouseClick('.office-slideshow[open] button[aria-label="关闭"]');
    await until(()=>evaluate('!'+ui(stage)),'close the show');
  };
  const sample = (ms=null) => evaluate(`(() => {
    const target=${ui(show('5'))};
    const emphasis=${ui(show('4'))};
    if(${ms}!==null) for(const a of window.playbackGroup){a.pause();a.currentTime=${ms}}
    const plot=emphasis.querySelector(':scope > svg.office-slide-geometry > path');
    const color=getComputedStyle(plot ?? emphasis);
    const style=getComputedStyle(target);
    return {opacity:Number(style.opacity),clip:style.clipPath,color:plot ? color.fill : color.backgroundColor,
      alpha:Number(color.opacity)*Number(color.fillOpacity)};
  })()`);
  const fire = async count => {
    await mouseClick(next);
    const times=await evaluate(`(() => {
      const shown=${ui(stage)};
      const previous=window.playbackGroup ?? [];
      const effects=shown.getAnimations({subtree:true}).filter(a=>!previous.includes(a));
      window.playbackGroup=effects;
      return effects.map(a=>{a.pause();const t=a.effect.getTiming();return [t.delay,t.duration,t.iterations,t.direction]});
    })()`);
    assert.equal(times.length,count,JSON.stringify(times));
    return times;
  };
  await play();
  const initial=await sample();
  assert.equal(initial.opacity,0);
  assert.equal(initial.clip,'none');
  const times=await fire(2);
  assert.deepEqual(times.sort(),[[0,800,1,'normal'],[120,300,4,'alternate']]);
  const reveals=[];
  for (const ms of [0,120,400,420,720,800,1020,1320]) reveals.push({ms,...await sample(ms)});
  assert.match(reveals[0].clip,/100%/u);
  assert.match(reveals[2].clip,/50%/u);
  assert.doesNotMatch(reveals[5].clip,/[1-9]/u);
  assert.equal(reveals[5].opacity,1);
  for (const row of reveals) assert.equal(row.alpha,initial.alpha);
  for (const i of [0,1,4,7]) assert.equal(reveals[i].color,initial.color);
  for (const i of [3,6]) assert.equal(reveals[i].color,'rgb(33, 95, 170)');
  assert.notEqual(initial.color,reveals[3].color);
  const exitTimes=await fire(1);
  assert.deepEqual(exitTimes,[[0,800,1,'normal']]);
  const exits=[];
  for (const ms of [0,400,800]) exits.push({ms,...await sample(ms)});
  assert.deepEqual(exits.map(e=>e.opacity),[1,.5,0]);
  assert.ok(exits.every(e=>e.clip===reveals.at(-1).clip));
  await stop();
  await play();
  assert.deepEqual(await sample(),initial);
  const retirement=[];
  for (const mode of ['switch','stop']) {
    await fire(2);
    await sample(180);
    await evaluate('window.playbackGroup.forEach(a=>a.play())');
    if (mode==='switch') {
      const picker='.office-slideshow[open] select[aria-label="跳转幻灯片"]';
      await context.valueOf(picker,'1');
      await until(()=>evaluate(ui(stage)+'.dataset.slideId==="257"'),'move while the emphasis is active');
    } else {
      await stop();
      await play();
    }
    const at=await sample();
    await until(()=>evaluate('window.playbackGroup.length===2 && window.playbackGroup.every(a=>a.playState==="idle")'),'cancel previous effects');
    await evaluate('new Promise(resolve=>setTimeout(resolve,1450))');
    const after=await sample();
    assert.deepEqual(after,at);
    if (mode==='stop') assert.deepEqual(after,initial);
    retirement.push({mode,at,after});
    if (mode==='switch') {
      await shot('pptx-playback-previous-emphasis-disposed');
      await stop();
      await play();
      assert.deepEqual(await sample(),initial);
    }
  }
  await stop();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'playback-states.json'),JSON.stringify({
      file,times,exitTimes,initial,reveals,exits,retirement,
    },null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'playback-states.pptx'),readFileSync(path));
  }
  passed('PL-23','PL-24','PL-26');
}
