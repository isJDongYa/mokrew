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
// Check the exact files emitted by the paired C-12 compiler measurements.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync,realpathSync,lstatSync } from 'node:fs';
import { join,resolve } from 'node:path';
const video='pptx-55-audio-video-captions.pptx',narration='pptx-78-narration-and-saved-timings.pptx';
export const mediaInputs=[video,narration];
const sha=data=>createHash('sha256').update(data).digest('hex');
const canvas='.document-body .slide-surface[data-document-page="1"]:not([hidden])';

export async function checkEngineMediaPlayback(ctx){
  const {openOffice,project,host,activeDocument,ui,resize,hit,evaluate,until,passed,savedChecklistSamples,call}=ctx;
  const dir=resolve(process.env.MOKREW_PPTX_ENGINE_MEDIA_DIR);
  const proof={};
  const paired=JSON.parse(readFileSync(join(dir,'summary.json'),'utf8'));
  for(const [id,name] of [['P101',video],['P123',narration]]){
    const rows=paired.runs.filter(row=>row.id===id);
    assert.ok(rows.length>0&&rows.every(row=>row.status===0));
    const ref=rows.find(row=>row.key==='B');
    const bytes=readFileSync(join(dir,id+'-'+ref.index+'-B-playback.pptx'));
    assert.ok(rows.every(row=>row.row.saved.sha256===sha(bytes)));
    const target=join(project,name);
    const src=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx',name);
    assert.notEqual(realpathSync(target),realpathSync(src));
    assert.ok(lstatSync(target).isFile()&&lstatSync(target).nlink===1);
    assert.equal(sha(readFileSync(target)),ref.row.sha256);
    writeFileSync(target,bytes);
    assert.equal(sha(readFileSync(src)),ref.row.sha256);
    proof[id]={sha256:sha(bytes),runs:rows.length,command:ref.row.command};
  }
  const native=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.presentation;
  await resize(1540,960);
  await openOffice(video,canvas);
  const moved=(await native()).slides[0].elements.find(e=>e.id==='90');
  assert.deepEqual(moved.bounds,proof.P101.command.bounds);
  const frame=canvas+' [data-slide-text-object="slide:90"]';
  await hit('play the video inside the moved frame',frame+' button[aria-label="播放媒体"]:not(:disabled)');
  proof.P101.played=await until(()=>evaluate(`(() => {
    const player=${ui(frame+' video')};
    if(!player||player.readyState<2||player.paused||!player.videoWidth||player.currentTime<.43)return;
    return {width:player.videoWidth,height:player.videoHeight,time:player.currentTime,duration:player.duration};
  })()`),'decode video at the edited position');
  await ctx.toggleMax(false);
  await openOffice(narration,canvas);
  const [a,b]=(await native()).slides;
  assert.equal(a.transition.advanceAfterMs,4300);
  const ribbon='.document-ribbon:not([hidden])';
  await hit('edit presentation timings','.document-mode[aria-label="编辑"]');
  await hit('open slideshow controls',ribbon+' [role=tab][aria-label="放映"]');
  await hit('play the revised rehearsal',ribbon+' button[aria-label="从头放映"]:not(:disabled)');
  const show='.office-slideshow[open]',stage=show+' .office-slideshow-stage';
  await until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(a.id)),'display first rehearsed slide');
  await evaluate('window.__rehearsalStart=performance.now()');
  proof.P123.played=await until(()=>evaluate(`(() => {
    const player=${ui(stage+' [data-presentation-shape="91"] audio')};
    if(!player||player.readyState<2||player.paused||player.currentTime<.62)return;
    return {time:player.currentTime,duration:player.duration,volume:player.volume};
  })()`),'play the actual narration at its authored trim');
  await until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(b.id)),'advance to the next slide after the saved interval');
  proof.P123.advanceMs=await evaluate('performance.now()-window.__rehearsalStart');
  assert.ok(proof.P123.advanceMs>3800&&proof.P123.advanceMs<5500,JSON.stringify(proof.P123));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:12,y:14});
  await hit('leave slideshow',show+' button[aria-label="关闭"]');
  for(const [id,name] of [['P101',video],['P123',narration]])assert.equal(sha(readFileSync(join(project,name))),proof[id].sha256);
  writeFileSync(join(savedChecklistSamples,'media-playback.json'),JSON.stringify(proof,null,2));
  passed('PPTX C-12 exact exported media files, moved video and timed narration');
}
