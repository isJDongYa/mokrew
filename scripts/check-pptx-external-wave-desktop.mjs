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
// Run the externalWaveReview scenario via check-desktop.mjs. Only copies are opened.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { waveInputs } from './pptx-external-wave-inputs.mjs';

export const waveFixtures=[];
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const show='.office-slideshow[open]';
const stage=show+' .office-slideshow-stage';
const primary=stage+' [data-presentation-shape="91"]';
const paper='.slide-surface[data-document-page="1"]';
const cases=[];

export function prepareExternalWaveReview(project) {
  const env=process.env;
  const inputs=waveInputs(join(env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx'),
    env.MOKREW_PPTX_WAV_EXTERNAL,env.MOKREW_PPTX_WAV_MANIFEST,env.MOKREW_PPTX_WAV_NEW);
  for (const test of inputs) {
    const name='Audio-'+test.key+'-'+test.side+'.pptx';
    const raw=readFileSync(test.path);
    assert.equal(hash(raw),test.sha);
    writeFileSync(join(project,name),raw,{flag:'wx'});
    cases.push({...test,name});
  }
}

function captureAudio() {
  const log={events:[],samples:[],pages:[]};
  const start=performance.now();
  const release=new AbortController();
  let element;
  const snapshot=()=>({at:performance.now()-start,t:element.currentTime,duration:element.duration,
    ready:element.readyState,volume:element.volume,muted:element.muted,paused:element.paused,
    ended:element.ended,connected:element.isConnected,src:!!element.getAttribute('src'),
    local:element.currentSrc.startsWith('blob:'),error:element.error?.code});
  const inspect=e=>{
    if(!element && e.target instanceof HTMLAudioElement &&
        e.target.closest('.office-slideshow-stage [data-presentation-shape="91"]'))element=e.target;
    if(element && e.target===element)log.events.push({type:e.type,...snapshot()});
  };
  for (const type of ['loadstart','loadedmetadata','loadeddata','playing','timeupdate','play','canplay',
    'pause','seeked','seeking','ended','error','emptied','abort']) {
    document.addEventListener(type,inspect,{capture:true,signal:release.signal});
  }
  const step=()=>{
    const id=document.querySelector('.office-slideshow[open] .office-slideshow-stage')?.dataset.slideId;
    if (id && id!==log.pages.at(-1)?.id)log.pages.push({id,at:performance.now()-start});
    if(element && log.samples.length<1000)log.samples.push(snapshot());
    if (!release.signal.aborted)requestAnimationFrame(step);
  };
  requestAnimationFrame(step);
  window.__waveReview={log,stop:()=>release.abort(),snapshot:()=>element&&snapshot()};
}

export async function checkExternalWaveReview(context) {
  const {project,evaluate,ui,until,mouseClick,reopenSavedOffice,resize,activeDocument,passed,
    savedChecklistSamples,toggleMax}=context;
  const {tab,tool,open,edit,deck,status,wait,painted}=pptxGuideDesktopDriver(context);
  const report={build:readFileSync(join(resolve(process.env.MOKREW_DOCUMENT_TREE),'tree-lock.sha256'),'utf8').trim(),cases:[]};
  const path=join(savedChecklistSamples,'wave-review.json');
  const capture='window.__waveReview';
  const trace=()=>evaluate(capture+'.log');
  const closed=()=>evaluate(capture+'.snapshot()');
  const shown=(selector,label)=>wait(selector+':not(:disabled)',label);
  const button=(scope,title)=>scope+' button[aria-label="'+title+'"]';
  await resize(1490,950);
  for (const {name,key,side,sha,path:source,expected} of cases) {
    const file=join(project,name);
    const record={name,key,side,sha,runs:[]};
    report.cases.push(record);
    console.log('Wave input',name);
    const narration=key==='P123';
    if (report.cases.length>1) await toggleMax(false);
    await open(name);
    const first=await activeDocument();
    for(let round=0;round<2;round++) {
      if(round) {
        await reopenSavedOffice(name,paper);
        await edit();
        assert.notEqual(await activeDocument(),first);
      }
      const before=await status();
      assert.equal(before.dirty,false);
      const page=(await deck()).slides[0];
      const audio=page.elements.find(shape=>shape.id==='91');
      assert.equal(page.id,'256');
      assert.equal(audio.type,'audio');
      assert.equal(audio.playback.volume,expected.volume);
      assert.equal(!!audio.playback.autoplay,narration);
      const run={round,resource:audio.resourceId,playback:audio.playback,trim:audio.mediaTrim,
        revision:before.revision,exit:round?'close':'next'};
      record.runs.push(run);
      await tab('放映');
      await evaluate('('+captureAudio.toString()+')()');
      try {
        await tool('从头放映');
        await wait(primary,'audio frame on the live stage');
        if(!narration) {
          const play=button(primary,'播放媒体');
          await shown(play,'manual audio trigger available');
          assert(!(await trace()).events.some(e=>e.type==='playing'));
          await mouseClick(play);
        }
        await until(()=>evaluate(capture+'.log.events.some(e=>e.type==="playing")'),'real audio playing',5000);
        await until(()=>evaluate(capture+'.log.samples.some(e=>!e.paused && e.t>'+(narration?'.85':'.012')+')'),
          'playhead advanced past initial seek',3000);
        if(!narration) {
          await until(()=>evaluate(capture+'.log.events.some(e=>e.type==="ended")'),'natural end of the cue',2800);
        }
        if(!round) {
          // P123 has a 3.5 s advance timer. Do not click its Next button.
          if(!narration) await mouseClick(button(show,'下一页'));
          await until(()=>evaluate(ui(stage)+'?.dataset.slideId==="257"'),'stage reached slide 257',6500);
          await until(async()=>{const s=await closed();return s?.paused&&!s.src&&!s.connected&&!s.ready},
            'media released after slide change',4000);
        }
        await mouseClick(button(show,'关闭'));
        await until(()=>evaluate('!'+ui(show)),'exit presentation');
        await until(async()=>{const s=await closed();return s?.paused&&!s.src&&!s.connected&&!s.ready},
          'detached audio is paused, empty and has no source',4000);
        run.final=await closed();
        await painted();
        run.after=(await status()).revision;
        assert.equal(before.revision,run.after);
        assert.equal((await status()).dirty,false);
      } finally {
        await evaluate(capture+'.stop()');
        Object.assign(run,await trace());
        writeFileSync(path,JSON.stringify(report,null,2)+'\n');
      }
      const playing=run.events.find(e=>e.type==='playing');
      assert(playing.local && !playing.paused && !playing.muted);
      assert(Math.abs(playing.volume-expected.volume/100)<.001);
      assert(Math.abs(playing.duration*1000-expected.duration)<2);
      assert(!run.events.some(e=>e.error||e.type==='error'));
      const moving=run.samples.filter(e=>!e.paused&&!e.ended && e.at>=playing.at);
      assert(moving.length>=2 && moving.at(-1).t>moving[0].t);
      assert.equal(run.pages[0].id,'256');
      if(!round)assert.equal(run.pages[1].id,'257');
      if(narration) {
        assert.deepEqual(run.trim,{startMs:620,endMs:370});
        assert.equal(audio.playback.startDelayMs,330);
        assert(playing.t>=.60 && playing.t<1.05);
        assert(playing.at-run.pages[0].at>240);
        assert(!run.events.some(e=>e.type==='ended'));
        if(!round)assert(moving.at(-1).t>2.5);
      }else{
        const end=run.events.find(e=>e.type==='ended');
        assert(end.paused && Math.abs(end.t-.15)<.005);
      }
      assert.equal(hash(readFileSync(file)),sha);
      assert.equal(hash(readFileSync(source)),sha);
    }
    passed('Verified audio progress, release and reopen '+name);
  }
  writeFileSync(path,JSON.stringify(report,null,2)+'\n');
}
