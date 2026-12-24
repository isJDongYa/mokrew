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
// Opt-in externalWaveEnd. Never change the reference files or their automatic-show tests.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';
import { waveInputs } from './pptx-external-wave-inputs.mjs';

export const waveEndFixtures=[];
const cases=[];
const show='.office-slideshow[open]';
const stage=show+' .office-slideshow-stage';
const paper='.slide-surface[data-document-page="1"]';
const manual='[role=menuitemradio][aria-label="手动放映"]';

export function prepareExternalWaveEnd(project) {
  const env=process.env;
  const all=waveInputs(join(env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx'),
    env.MOKREW_PPTX_WAV_EXTERNAL,env.MOKREW_PPTX_WAV_MANIFEST,env.MOKREW_PPTX_WAV_NEW);
  for (const entry of all.filter(x=>x.key==='P123')) {
    const name='P123-manual-'+entry.side+'.pptx';
    const source=readFileSync(entry.path);
    assert.equal(sha256(source),entry.sha);
    writeFileSync(join(project,name),source,{flag:'wx'});
    cases.push({...entry,name});
  }
  assert.deepEqual(cases.map(x=>x.side),['source','29182','30324']);
}

// Capture the synchronous completion signal before finishPass seeks back.
// No calls to HTMLMediaElement methods and no artificial playback clock.
function observe() {
  const log={events:[],samples:[],pages:[]};
  const start=performance.now();
  const release=new AbortController();
  let audio,source;
  const snapshot=()=>audio && ({at:performance.now()-start,t:audio.currentTime,duration:audio.duration,
    ready:audio.readyState,network:audio.networkState,buffered:audio.buffered.length,volume:audio.volume,muted:audio.muted,paused:audio.paused,rate:audio.playbackRate,
    ended:audio.ended,connected:audio.isConnected,src:!!audio.getAttribute('src'),
    local:audio.currentSrc.startsWith('blob:'),error:audio.error?.code});
  const inspect=e=>{
    if (!audio && e.target instanceof HTMLAudioElement &&
        e.target.closest('.office-slideshow-stage [data-presentation-shape="91"]')) audio=e.target;
    if (audio && e.target===audio && e.type==='playing') source=audio.currentSrc;
    if (audio && e.target===audio) log.events.push({type:e.type,...snapshot()});
  };
  for (const type of ['loadstart','loadedmetadata','playing','play','pause','seeked','seeking',
    'ended','error','emptied','abort','slide-clip-finished']) {
    document.addEventListener(type,inspect,{capture:true,signal:release.signal});
  }
  const step=()=>{
    if (release.signal.aborted) return;
    const id=document.querySelector('.office-slideshow[open] .office-slideshow-stage')?.dataset.slideId;
    if (id && id!==log.pages.at(-1)?.id) log.pages.push({id,at:performance.now()-start});
    if (audio && log.samples.length<2500) log.samples.push(snapshot());
    requestAnimationFrame(step);
  };
  requestAnimationFrame(step);
  // Probe only the local blob for this narration. No file or network requests.
  const metadata=()=>new Promise((resolve,reject)=>{
    if (!source?.startsWith('blob:')) throw new Error('Missing local narration URL');
    const probe=new Audio();
    const deadline=setTimeout(()=>reject(new Error('Local metadata timeout')),3000);
    const finish=()=>{
      clearTimeout(deadline);
      const result={duration:probe.duration,error:probe.error?.code};
      probe.onloadedmetadata=probe.onerror=null;
      probe.removeAttribute('src');
      resolve(result);
    };
    probe.preload='metadata';
    probe.onloadedmetadata=probe.onerror=finish;
    probe.src=source;
  });
  window.__waveEnd={log,stop:()=>release.abort(),snapshot,metadata};
}

function verifyPlayback(run) {
  const {events,samples,pages,reset,final}=run;
  const start=.620;
  const end=9.051875-.370;
  assert.deepEqual(pages.map(p=>p.id),['256']);
  assert.equal(events.filter(e=>e.type==='play').length,1);
  assert.equal(events.filter(e=>e.type==='slide-clip-finished').length,1);
  assert(!events.some(e=>e.error || e.type==='error' || e.type==='ended'));
  const first=events.find(e=>e.type==='playing');
  const stop=events.find(e=>e.type==='slide-clip-finished');
  assert(first.local && !first.paused && !first.muted && first.rate===1);
  assert(Math.abs(first.volume-.26)<.001 && Math.abs(first.duration-9.051875)<.00001);
  assert(Math.abs(first.t-start)<.020 && first.at-pages[0].at>240);
  const moving=samples.filter(e=>!e.paused && e.at>=first.at && e.at<stop.at);
  assert(moving.length>=2 && moving[0].t<1 && moving.at(-1).t>8.60);
  assert(moving.every(e=>e.connected && e.local && !e.muted && !e.error && e.rate===1 && e.t<end+.020));
  assert(stop.connected && stop.local && stop.paused && !stop.ended);
  assert(stop.t>=end-.001 && stop.t<end+.020, 'stop at duration minus the 370 ms trim');
  assert(events.some(e=>e.type==='seeked' && e.at>stop.at && e.paused && Math.abs(e.t-start)<.001));
  assert(reset.at-stop.at>=450 && reset.paused && reset.local && reset.connected && Math.abs(reset.t-start)<.001);
  assert(final.paused && !final.src && !final.connected && final.ready===0);
  assert(final.network===0 && final.buffered===0 && final.t===0 && final.duration===null);
}

export async function checkExternalWaveEnd(context) {
  const {project,evaluate,ui,until,mouseClick,reopenSavedOffice,resize,activeDocument,passed,
    hit,saveDocument,savedChecklistSamples,toggleMax}=context;
  const g=pptxGuideDesktopDriver(context);
  const report={build:readFileSync(join(process.env.MOKREW_DOCUMENT_TREE,'tree-lock.sha256'),'utf8').trim(),cases:[]};
  const flush=()=>writeFileSync(join(savedChecklistSamples,'wave-end.json'),JSON.stringify(report)+'\n');
  const probe='window.__waveEnd';
  const state=()=>evaluate(probe+'.snapshot()');
  await resize(1490,950);
  for (const {name,side,sha,path:source,expected} of cases) {
    console.log('P123 end trim',side);
    const file=join(project,name);
    const record={name,side,sha,steps:[]};
    report.cases.push(record);
    await g.open(name);
    const original=await activeDocument();
    const initial=await g.status();
    const settings=(await g.deck()).showProperties;
    assert.equal(settings.useTimings,true);
    const check=async(label,useTimings,dirty,offset)=>{
      await g.painted();
      const {revision,cursor,dirty:changed}=await g.status();
      const {slides,showProperties}=await g.deck();
      const page=slides[0];
      const audio=page.elements.find(x=>x.id==='91');
      const {playback,mediaTrim}=audio;
      const step={label,revision,cursor,dirty:changed,showProperties,advanceAfterMs:page.transition?.advanceAfterMs,
        resource:audio.resourceId,playback,mediaTrim};
      record.steps.push(step);
      flush();
      assert.equal(changed,dirty);
      if(offset!==undefined) assert.equal(cursor,initial.cursor+offset);
      assert.deepEqual(showProperties,{...settings,useTimings});
      assert.equal(page.id,'256');
      assert.equal(step.advanceAfterMs,3500);
      assert.equal(audio.type,'audio');
      assert.equal(playback.volume,expected.volume);
      assert.equal(playback.autoplay,true);
      assert.equal(playback.startDelayMs,330);
      assert.deepEqual(mediaTrim,{startMs:620,endMs:370});
      assert.deepEqual(playback,record.steps[0].playback);
      return step;
    };
    await check('open',true,false,0);
    await g.tab('放映');
    await g.tool('放映方式');
    await g.wait(manual+'[aria-checked="false"]','automatic timings initially on');
    for (const [action,timed] of [['手动放映',false],['撤销',true],['重做',false]]) {
      const previous=record.steps.at(-1).revision;
      if(action==='手动放映') await hit(action,manual);
      else await g.history(action);
      await until(async()=> (await g.status()).revision>previous,'committed '+action);
      await check(action,timed,!timed,timed?0:1);
      assert.equal(sha256(readFileSync(file)),sha);
    }
    await saveDocument();
    await check('save',false,false,1);
    const saved=readFileSync(file);
    const parts=unzipSync(saved);
    record.changed=changedParts(readFileSync(source),saved);
    record.saved=sha256(saved);
    record.wav=Object.keys(parts).filter(k=>parts[k].length===expected.bytes && sha256(parts[k])===expected.sha);
    record.wavSha=expected.sha;
    flush();
    assert.deepEqual(record.changed,['ppt/presProps.xml']);
    assert.equal(record.wav.length,1);
    assert.match(Buffer.from(parts['ppt/presProps.xml']).toString(),/<p:showPr\b[^>]*\buseTimings="0"/);
    assert.match(Buffer.from(parts['ppt/slides/slide1.xml']).toString(),/<p:transition\b[^>]*\badvTm="3500"/);
    writeFileSync(join(savedChecklistSamples,name),saved);
    await reopenSavedOffice(name,paper);
    await g.edit();
    record.newSession=(await activeDocument())!==original;
    assert(record.newSession);
    const cold=await check('reopen',false,false);
    await g.tab('放映');
    await evaluate('('+observe.toString()+')()');
    try {
      await g.tool('从头放映');
      await g.wait(stage+' [data-presentation-shape="91"]','live narration');
      await until(()=>evaluate(probe+'.log.events.some(e=>e.type==="playing")'),'audio plays',5000);
      await until(()=>evaluate(probe+'.log.events.some(e=>e.type==="slide-clip-finished")'),'trim boundary',12500);
      await sleep(550);
      record.reset=await state();
      record.blobBefore=await evaluate(probe+'.metadata()');
      assert.deepEqual(record.blobBefore,{duration:expected.duration/1000});
      assert.equal(await evaluate(ui(stage)+'?.dataset.slideId'),'256');
      // Auto-hidden show controls need a real pointer movement after the narration.
      await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',x:12,y:await evaluate('innerHeight-12')});
      await until(()=>evaluate('getComputedStyle('+ui(show+' .office-slideshow-controls')+').opacity==="1"'),
        'show controls visible');
      await mouseClick(show+' button[aria-label="关闭"]');
      await until(()=>evaluate('!'+ui(show)),'presentation closed');
      await until(async()=>{const s=await state();return s?.paused&&!s.src&&!s.connected&&!s.ready&&!s.network&&!s.buffered},
        'audio released after close',4000);
      record.final=await state();
    } finally {
      await evaluate(probe+'.stop()');
      Object.assign(record,await evaluate(probe+'.log'));
      flush();
    }
    verifyPlayback(record);
    const after=await check('exit',false,false);
    assert.equal(after.revision,cold.revision);
    record.blobInEditor=await evaluate(probe+'.metadata()');
    const id=await activeDocument();
    const title='.tab button.title[aria-label="'+name+'"]';
    await toggleMax(false);
    await hit('close the saved P123 copy',title+' ~ .tab-close');
    await until(()=>evaluate('!'+ui(title)),'tab closed');
    await context.host.runtime.dispatch('document.discard',{id});
    record.blobAfter=await evaluate(probe+'.metadata()');
    flush();
    assert.deepEqual(record.blobAfter,{duration:null,error:4});
    await evaluate('delete window.__waveEnd');
    assert.equal(sha256(readFileSync(file)),record.saved);
    assert.equal(sha256(readFileSync(source)),sha);
    record.immutable=true;
    flush();
    passed('P123 manual advance copy, real narration trim, reset and release '+side);
  }
}
