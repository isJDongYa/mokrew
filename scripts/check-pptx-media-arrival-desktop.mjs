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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';

const file='pptx-55-audio-video-captions.pptx';
export const mediaArrivalFixtures=[file];
const sha=b=>createHash('sha256').update(b).digest('hex');
const show='.office-slideshow[open]',stage=show+' .office-slideshow-stage';
const start='.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]';

export async function checkMediaArrivalDesktop(ctx) {
  const {host,activeDocument,resize,tree,openOffice,project,mouseClick,ui,evaluate,until,shot,savedChecklistSamples:out}=ctx;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const raw=readFileSync(path),source=open(file,raw);
  const report={file,source:sha(raw),build:sha(readFileSync(join(tree,'tree-lock.json'))),runs:[]};
  const write=()=>writeFileSync(join(out,'arrival.json'),JSON.stringify(report,null,2));
  const id='256',shapeId='91';
  const audio=source.ast().presentation.slides[0].elements.find(s=>s.id===shapeId);
  source.apply({kind:'document.batch',commands:[
    {kind:'presentation.setMediaPlayback',slideId:id,shapeId,playback:{autoplay:true,loop:true,muted:true,startDelayMs:150,playAcrossSlides:1}},
    {kind:'presentation.setShowProperties',selection:{kind:'all'},loop:false,useTimings:true},
    {kind:'presentation.setSlideTransition',slideId:id,transition:{type:'cut',advanceAfterMs:3650}},
    {kind:'presentation.setSlideTransition',slideId:'257',transition:{type:'cut',advanceOnClick:true}}
  ]});
  assert.ok(source.undo());assert.ok(source.redo());
  writeFileSync(path,source.serialize());source.close();
  report.prepared=sha(readFileSync(path));writeFileSync(join(out,'timed.pptx'),readFileSync(path));
  await resize(1510,960);
  await openOffice(file,'.document-body .slide-surface[data-document-page="1"]:not([hidden])');
  const doc=await activeDocument();
  const runtime=host.runtime,provider='mokrew.document.pptx';
  const engine=runtime.tree.startById(provider),projectView=engine.driver.projection;
  const status=()=>runtime.dispatch('document.status',{id:doc});
  const before=await status();
  const timing=()=>engine.project(doc,{view:'presentation-timing-structure',slideId:id});
  const schedule=await timing();
  assert.ok(schedule.total>0);
  report.schedule=schedule;
  const read=()=>evaluate('(()=>{const stage='+ui(stage)+';if(!stage)return null;const frame=stage.querySelector(\'[data-presentation-shape="91"]\');const media=frame?.querySelector("audio");return {slide:stage.dataset.slideId,frame:!!frame,playing:!!media&&!media.paused,mounted:!!media,issue:frame?.querySelector("[data-slide-media-status]")?.dataset.slideMediaStatus,src:media?.hasAttribute("src"),now:performance.now()}})()');
  const settle=()=>evaluate('new Promise(ok=>requestAnimationFrame(()=>requestAnimationFrame(()=>ok(true))))');
  let task;
  engine.driver.projection=async function(...args){
    const request=args[1],pending=task;
    const value=await projectView.apply(this,args);
    if (pending && request.view==='presentation-playback' && request.action==='asset' && request.resource===audio.resourceId) {
      pending.seen=true;
      pending.digest=sha(Buffer.from(value.base64,'base64'));
      await pending.gate.promise;
      pending.released=true;
      if(pending.mode==='failure')throw new Error('Audio source unavailable during playback');
    }
    return value;
  };
  try{
    for(const mode of ['late','failure','departed']){
      task={mode,gate:Promise.withResolvers()};
      if (mode!=='late') await ctx.hit('return to first page','.office-nav [data-slide-number="1"]');
      await mouseClick(start);
      await until(async()=> (await read())?.slide===id,'mount the original page');
      const first=await read();
      await until(()=>task.seen,'wait for the original audio bytes');
      const suspended=await read();
      assert.ok(suspended.frame && !suspended.mounted);
      if(mode==='departed'){
        await until(async()=>{const v=await read();return v?.slide==='257' && !v.frame},'retire the first scene while audio is in flight');
      }
      task.gate.resolve();
      await until(()=>task.released,'settle the held asset');
      if(mode==='late')await until(async()=> (await read())?.playing,'start playback after arrival');
      if(mode==='failure')await until(async()=> (await read())?.issue==='missing-source','explain unavailable media');
      if(mode==='departed') await settle();
      const received=await read();
      assert.equal(received.slide,mode==='departed'?'257':'256');
      if (mode==='departed') assert.ok(!received.mounted && !received.frame);
      if (mode==='failure') assert.equal(received.issue,'missing-source');
      if (mode==='late') assert.ok(received.playing && received.src);
      if (mode!=='departed') await shot('media-'+mode);
      if(mode==='failure')assert.equal(received.mounted,false);
      if(mode==='departed')assert.equal(received.slide,'257');
      if(mode==='late')await evaluate('window.pendingMediaProbe='+ui(stage)+'.querySelector("audio");true');
      await until(async()=>{const v=await read();return v?.slide==='257'&&!v.frame},'advance on the slide clock, independent of media');
      await settle();
      const next=await read();
      assert.equal(next.playing,false);
      assert.ok(!next.frame && !next.mounted && !next.issue);
      assert.ok(next.now-first.now>=3450);
      if(mode==='departed')await shot('media-'+mode);
      if(mode==='late')assert.ok(await evaluate('window.pendingMediaProbe.paused && !window.pendingMediaProbe.isConnected'));
      for (const type of ['keyDown','keyUp']) await ctx.call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
      await until(async()=>!(await read()),'leave slideshow');
      assert.deepEqual(await timing(),schedule);
      report.runs.push({mode,first,suspended,received,next,digest:task.digest});
      write();
      console.log('Media',mode,received.slide,received.playing,received.issue,next.slide);
    }
    const seed=runtime.tree.seed;
    const bond=seed.facts().find(f=>f.consumer===provider && f.trait==='sand.canvas' && !f.revoked);
    assert.ok(bond);seed.retire(bond.transaction);
    const device=await engine.project(doc,{view:'document-device'});
    assert.equal(device.available,false);
    const frozen=await timing();
    assert.deepEqual(frozen,schedule);
    const now=await status();
    assert.equal(now.revision,before.revision);assert.equal(now.cursor,before.cursor);
    assert.equal(sha(readFileSync(path)),report.prepared);
    report.unavailable={device,revision:now.revision,total:frozen.total};
    write();
  } finally {task?.gate.resolve();engine.driver.projection=projectView}
}
