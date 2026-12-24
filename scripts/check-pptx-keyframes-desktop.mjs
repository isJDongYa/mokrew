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
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const name = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
export const pptxKeyframeFixtures = [name];
const ribbon = '.document-ribbon:not([hidden])';
const dialog = '.office-slideshow[open]';
const stage = dialog + ' .office-slideshow-stage';
const picker = dialog + ' select[aria-label="跳转幻灯片"]';
const editor = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';

export async function checkPptxKeyframesDesktop(context) {
  const { openOffice, project, resize, ui, evaluate, valueOf, hit, until, call, toggleMax, passed, savedChecklistSamples } = context;
  const engine = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree','node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
  const {createPptxDocumentSession: open} = await import(pathToFileURL(engine));
  const path = join(project, name);
  const d = open(name, readFileSync(path));
  for (let i=0;i<4;i++) d.apply({kind:'presentation.duplicateSlide',slideId:'256'});
  d.apply({kind:'presentation.setSlideHidden',slideId:'257',hidden:true});
  d.apply({kind:'presentation.setShowProperties',loop:true});
  const presets = ['appear','fly-in','change-fill-color','fade-out','motion-path'];
  const ids = d.ast().presentation.slides.filter(s=>!s.hidden).map(s=>s.id);
  for (const [i,preset] of presets.entries()) {
    const extra = [{},{accelerate:25,decelerate:10,repeatTimes:2,autoReverse:true},{color:'#215FAA'},{},
      {motionPath:'M 0 0 C 0.04 0 0.08 0.11 0.10 0.13 E',trigger:'shapeClick',triggerShapeId:'4'}][i];
    d.apply({kind:'presentation.addAnimation',slideId:ids[i],shapeId:'5',preset,trigger:'onClick',durationMs:600,...extra});
  }
  const input = d.serialize();
  d.close();
  const temp = open(name,input);
  const native = ids.map(slideId=>temp.preview({view:'pptx-agent-ast',selector:{scope:'timing',detail:true,slideId}}).pptx);
  assert.deepEqual(native.map(page=>page.animations.items[0].preset),presets);
  assert.ok(native.every(page=>page.playbackEffects.items[0].playback==='direct'));
  assert.equal(native[1].schedule.items[0].end,2400);
  temp.close();
  writeFileSync(path,input);
  await resize(1640,980);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(name,editor);
  await hit('enter the presentation editor','.document-mode[aria-label="编辑"]');
  const tab = name=>hit('show '+name,ribbon+' [role=tab][aria-label="'+name+'"]');
  await tab('放映');
  await hit('play all native effects',ribbon+' button[aria-label="从头放映"]');
  const observed=[];
  for (const [i,id] of ids.entries()) {
    if (i) await valueOf(picker,String(i));
    await until(()=>evaluate(ui(stage)+'?.dataset.slideId === '+JSON.stringify(id)), 'reach '+id);
    const sample=await evaluate(`(() => {
      const surface=${ui(stage)}.querySelector('.slide-surface');
      const shape=surface.querySelector('[data-presentation-shape="5"]');
      const before=getComputedStyle(shape).opacity;
      ${i===4 ? "surface.querySelector('[data-presentation-shape=\"4\"]')" : ui(dialog+' button[aria-label="下一页"]')}.click();
      const a=shape.getAnimations({subtree:true}).find(a=>a.effect.getTiming().duration===600);
      if(!a)return {error:'no effect',before};
      const opts=a.effect.getTiming(),node=a.effect.target;
      a.pause();
      const samples=[0,300,600,1200,2400].map(ms=>{
        a.currentTime=ms;
        const css=getComputedStyle(node),rect=node.getBoundingClientRect();
        return {opacity:Number(css.opacity),color:node instanceof SVGElement?css.fill:css.backgroundColor,x:rect.x,y:rect.y};
      });
      return {before,frames:a.effect.getKeyframes(),samples,opts,width:surface.getBoundingClientRect().width};
    })()`);
    assert.ok(!sample.error,JSON.stringify([i,sample]));
    observed.push(sample);
  }
  const [appear,fly,fill,fade,pathEffect]=observed;
  assert.equal(appear.before,'0');
  assert.deepEqual(appear.samples.slice(0,3).map(s=>s.opacity),[1,1,1]);
  assert.equal(fly.opts.iterations,4);
  assert.equal(fly.opts.direction,'alternate');
  assert.match(fly.opts.easing,/cubic-bezier/u);
  const [start,mid,end,back,finish]=fly.samples;
  assert.ok(start.y>mid.y && mid.y>end.y && Math.abs(start.y-back.y)<1 && Math.abs(start.y-finish.y)<1);
  assert.equal(new Set(fill.samples.slice(0,3).map(s=>s.color)).size,3);
  assert.equal(fill.samples[2].color,'rgb(33, 95, 170)');
  assert.deepEqual(fade.samples.slice(0,3).map(s=>s.opacity),[1,.5,0]);
  assert.equal(pathEffect.frames.length,31);
  const [a,b,c]=pathEffect.samples;
  assert.ok(a.x<b.x && b.x<c.x && a.y<b.y && b.y<c.y);
  assert.ok(Math.abs((c.x-a.x)/pathEffect.width-.10)<.002,JSON.stringify(pathEffect.samples));
  await hit('leave playback',dialog + ' button[aria-label="关闭"]');
  const output = savedChecklistSamples ?? join(project,'pptx-proof');
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'timed-58.json'),JSON.stringify({native,observed},null,2));
  await tab('工具');
  const video = join(output,name.replace('.pptx','.webm'));
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
  try {
    await hit('open the timeline exporter',ribbon+' button[aria-label="按换页计时导出视频"]');
    const events = '顺序 4 5 4\n1 100\n2.4 50 500\n3 200\n暂停 1 300 400\n结束 2 1100';
    const run = rounds=>evaluate(`(() => {
      const form=document.querySelector('.form-popover form');
      const fields=form.querySelectorAll('input');
      fields[0].value='1000';
      fields[1].value=${JSON.stringify(rounds)};
      form.querySelector('select').value='15';
      form.querySelector('textarea').value=${JSON.stringify(events)};
      form.requestSubmit();
    })()`);
    await run('');
    const notice = "document.querySelector('.form-popover-error:not([hidden]),#notice')?.textContent || ''";
    await until(()=>evaluate('('+notice+').includes("100")'),'require a finite repeat count');
    assert.ok(!existsSync(video));
    await run('1');
    const result=await until(async()=>existsSync(video)?'done':(await evaluate(notice))?.replace(/^.*100.*$/u,''),'encode the routed show',60000);
    assert.equal(result,'done');
    const probe=JSON.parse(execFileSync('ffprobe',['-v','error','-show_packets','-show_format','-of','json',video]));
    assert.equal(Number(probe.format.duration),3.5);
    const keys=probe.packets.filter(p=>p.flags.includes('K')).map(p=>Number(p.pts_time));
    assert.ok(keys.includes(1.4) && keys.includes(2.533),JSON.stringify(keys));
    const decoded = execFileSync('ffmpeg',['-v','error','-i',video,'-vf','scale=240:135,format=gray','-fps_mode','passthrough','-f','rawvideo','-'],{maxBuffer:4*1024*1024});
    const bytes=240*135;
    const change=(i,j)=>decoded.subarray(i*bytes,(i+1)*bytes).reduce((sum,v,k)=>sum+Math.abs(v-decoded[j*bytes+k]),0);
    assert.equal(decoded.length,bytes*53);
    console.log('58 pixel differences', [change(5,9),change(3,14),change(23,28),change(30,35)]);
    assert.ok(change(5,9)<change(3,14)/4,'fade holds during pause and resumes in the next frame');
    assert.ok(change(23,28)>5000 && change(30,35)>5000,'both timed clicks move the same object');
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  assert.deepEqual(readFileSync(path),input);
  await toggleMax(false);
  passed('PPTX K184 K275 five native effects, finite event route, repeated trigger and held video frames');
}
