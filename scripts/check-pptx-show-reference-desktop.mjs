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
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { comparePlayback } from './pptx-show-comparison.mjs';

const input55 = 'pptx-55-audio-video-captions.pptx';
const input58 = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const input16 = 'V016-intake-gate-trigger.pptx';
export const pptxShowReferenceFixtures = [input55,input58,join('powerpoint-interop',input16)];
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const dialog = '.office-slideshow[open]';
const stage = dialog+' .office-slideshow-stage';
const shape = id => stage+' [data-presentation-shape="'+id+'"]';
const ribbon = '.document-ribbon:not([hidden])';
const button = name => dialog+' button[aria-label="'+name+'"]';

// A fresh desktop project is used for these three fixtures. 58 is a blank
// animation authoring fixture. Keep the authored file for both vendor players.
export async function checkPptxShowReferenceDesktop(context) {
  const { call, evaluate, hit, mouseClick, openOffice, passed, project, resize, savedChecklistSamples, ui, until, toggleMax } = context;
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createPptxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const build = readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  const out = resolve(process.env.MOKREW_PPTX_SHOW_EVIDENCE ?? join(savedChecklistSamples ?? project, 'pptx-show-reference'));
  mkdirSync(out,{recursive:true});
  const cases = [];
  const start = async (key,file) => {
    const path = join(project,file);
    const source = readFileSync(path);
    const deck = open(file,source);
    if (file===input58) {
      deck.apply({kind:'presentation.addAnimation',slideId:'256',shapeId:'5',
        trigger:'onClick',preset:'fade',durationMs:600});
      writeFileSync(path,deck.serialize({archiveMode:'full'}));
    }
    deck.close();
    const input = readFileSync(path);
    const d = open(file,input);
    const page = d.ast().presentation.slides[0];
    const {schedule} = d.preview({view:'pptx-agent-ast',selector:{scope:'timing',slideId:page.id,detail:true}}).pptx;
    const media = page.elements.filter(e=>e.type==='video'||e.type==='audio')
      .map(e=>({kind:e.type,id:e.id,playback:e.playback,resource:digest(d.readPreviewResource(e.resourceId).bytes)}));
    const row = {key,file,source:digest(source),sha256:digest(input),schedule:schedule.items,media,events:[]};
    cases.push(row);
    d.close();
    writeFileSync(join(out,file),input);
    await openOffice(file,'.document-body .slide-surface[data-document-page="1"]:not([hidden])');
    if (await evaluate("Boolean("+ui('.document-mode[aria-label="编辑"]')+")")) await hit('edit '+key,'.document-mode[aria-label="编辑"]');
    await hit('show ribbon',ribbon+' [role=tab][aria-label="放映"]');
    await mouseClick(ribbon+' button[aria-label="从当前页放映"]');
    await at('256');
    return row;
  };
  const at = id => until(()=>evaluate(ui(stage)+'?.dataset.slideId === '+JSON.stringify(id)), 'show slide '+id);
  const capture = async (row,action,target,ms,extra={}) => {
    const measured = await evaluate(`(() => {
      const s=${ui(stage)}, p=s.querySelector('.slide-surface'), node=${ui(shape(target))};
      const box=p.getBoundingClientRect(), bounds=node.getBoundingClientRect();
      return {slideId:s.dataset.slideId,opacity:Number(getComputedStyle(node).opacity),
        x:(bounds.x-box.x)/box.width,y:(bounds.y-box.y)/box.height,
        clip:{x:box.x,y:box.y,width:box.width,height:box.height,scale:1}};
    })()`);
    const {clip,...frame} = measured;
    const {data} = await call('Page.captureScreenshot',{format:'png',clip,fromSurface:true});
    const bytes = Buffer.from(data,'base64');
    const name = row.key+'-'+row.events.length+'.png';
    writeFileSync(join(out,name),bytes);
    row.events.push({action,target,ms,...frame,...extra,frame:name,image:digest(bytes)});
  };
  const nextBack = async (row,target) => {
    await mouseClick(button('下一页'));
    await at('257');
    const ordinal = row.events.at(-1).click+1;
    row.events.push({action:'next',slideId:'257',click:ordinal});
    await mouseClick(button('上一页'));
    await at('256');
    await capture(row,'back',target,0,{click:ordinal+1});
    await hit('finish '+row.key,button('关闭'));
    await toggleMax(false);
  };
  await resize(1536,944);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  const movie = await start('55',input55);
  assert.deepEqual(movie.media.map(m=>m.id),['90','91']);
  const player = shape('90')+' video';
  await capture(movie,'poster','90',0,{click:0});
  await mouseClick(shape('90')+' .office-slide-play');
  await until(()=>evaluate(ui(player)+'?.videoWidth > 0 && '+ui(player)+'.currentTime > .04'),'decode movie');
  const duration = await evaluate(`(() => {const v=${ui(player)};v.pause();return Math.round(v.duration*1000)})()`);
  assert.ok(Number.isFinite(duration)&&duration>0);
  for(const ms of [0,Math.round(duration/2),duration]){
    await evaluate(ui(player)+'.currentTime='+ms/1000);
    await until(()=>evaluate('!'+ui(player)+'.seeking && '+ui(player)+'.readyState>=2'),'settle movie frame');
    const actual = await evaluate('Math.round('+ui(player)+'.currentTime*1000)');
    assert.ok(Math.abs(actual-ms)<=2);
    await capture(movie,'video','90',ms,{click:1,start:0,end:duration,actual});
  }
  await nextBack(movie,'90');
  for(const [key,file,trigger,delay,duration] of [['58',input58,null,0,600],['V16',input16,'4',250,420]]){
    const row = await start(key,file);
    assert.equal(row.schedule[0].end,delay+duration);
    await until(()=>evaluate('getComputedStyle('+ui(shape('5'))+').opacity==="0"'),'entrance initially hidden');
    await capture(row,'before','5',0,{click:0});
    const source = trigger ? shape(trigger) : button('下一页');
    const action = trigger ? 'trigger' : 'advance';
    // Advance only the real Web Animation. Sampling its local time removes
    // workstation load and screenshot latency from the measured keyframes.
    await evaluate(ui(source)+'.click()');
    const anim = ui(shape('5'))+'.getAnimations({subtree:true}).find(a=>a.effect.getTiming().duration==='+duration+')';
    await until(()=>evaluate('Boolean('+anim+')'),'real entrance animation');
    for(const ms of [...new Set([0,delay,delay+duration/2,delay+duration])]){
      const timing = await evaluate(`(() => {
        const a=${anim};a.pause();a.currentTime=${ms};
        const opt=a.effect.getTiming();return {start:opt.delay,end:Math.round(a.effect.getComputedTiming().endTime)};
      })()`);
      assert.deepEqual(timing,{start:delay,end:delay+duration});
      await capture(row,action,'5',ms,{click:1,trigger,...timing});
      assert.ok(Math.abs(row.events.at(-1).opacity-Math.max(0,(ms-delay)/duration))<.01);
    }
    // Replay at native speed before navigating. History captures elapsed
    // presentation time, while pausing above advances only the animation.
    await evaluate(`(async () => {
      const a=${anim};a.currentTime=0;a.play();await a.finished;return a.playState;
    })()`);
    await nextBack(row,'5');
    assert.equal(row.events.at(-1).opacity,1);
  }
  const local = {application:'Mokrew',version:build,cases};
  writeFileSync(join(out,'mokrew.json'),JSON.stringify(local,null,2)+'\n');
  const reports = {};
  for (const [app,env] of [['External','MOKREW_PPTX_EXTERNAL_SHOW'],['PowerPoint','MOKREW_PPTX_POWERPOINT_SHOW']]) {
    const path=process.env[env];
    if (app==='PowerPoint' && !path && process.env.MOKREW_PPTX_INCLUDE_POWERPOINT!=='1') continue;
    reports[app]=path?await comparePlayback(local,JSON.parse(readFileSync(path,'utf8')),app,out,resolve(path,'..')):{status:'missing'};
  }
  writeFileSync(join(out,'comparison.json'),JSON.stringify(reports,null,2)+'\n');
  for(const result of Object.values(reports)) assert.notEqual(result.status,'different',JSON.stringify(result));
  passed('PPTX K234 Mokrew playback 55, 58, V16; external status '+JSON.stringify(reports));
}
