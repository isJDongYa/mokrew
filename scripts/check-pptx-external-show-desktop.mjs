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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { commitSlideText, selectSlideText } from './check-pptx-text-input.mjs';
import { action,timedState,readTimedHandoff,inspectTimedParts,timedSource } from './pptx-external-timed-handoff.mjs';

const page=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const ribbon='.document-ribbon:not([hidden]) ';
const tab=name=>ribbon+'[role=tab][aria-label="'+name+'"]';
const button=name=>ribbon+'button[aria-label="'+name+'"]:not(:disabled)';
const show='.office-slideshow[open]';
const stage=show+' .office-slideshow-stage';
const next=show+' button[aria-label="下一页"]';

export async function checkPptxTimedHandoff(ctx,getPath,saveAndReopen) {
  const {activeDocument,host,resize,openOffice,hit,until,evaluate,ui,mouseClick,call,savedChecklistSamples,passed}=ctx;
  await resize(1700,1050);
  await openOffice(timedSource,page(1));
  const dispatch=async(action,fields={})=>host.runtime.dispatch('document.'+action,{id:await activeDocument(),...fields});
  const read=async selector=>(await dispatch('preview',{view:'pptx-agent-ast',selector})).content.pptx;
  const proof=changed=>readTimedHandoff(read,changed);
  const input=await proof(false);
  const before=inspectTimedParts(readFileSync(getPath()),input);
  const edit=async()=>{
    const button='.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ui(button)+')'))await hit('edit the timed handoff',button);
    await until(()=>evaluate('Boolean('+ui('.document-mode[aria-label="只读"]:not([aria-busy])')+')'),'finish edit mode');
  };
  const key=async (key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const navigate=async n=>{
    await hit('open slide '+n,'.office-nav [data-slide-number="'+n+'"]');
    await until(()=>evaluate('Boolean('+ui(page(n))+')'),'activate slide '+n);
  };
  const initial=(await dispatch('status')).cursor;
  const history=[];
  const verify=async changed=>{
    await until(async()=>{
      const {cursor,revision}=await dispatch('status');
      const current=action==='advance'?2:5;
      return cursor===initial+Number(changed)&&await evaluate(ui(page(current))+'?.dataset.documentRevision==="'+revision+'"');
    },'commit '+action+' with history '+Number(changed));
    const state=await proof(changed);
    history.push(state);
  };
  await edit();
  if(action!=='verify'){
    if(action==='advance'){
      await navigate(2);
      await hit('activate transitions',tab('切换'));
      const after=ribbon+'input[aria-label="间隔 (秒)"]';
      await until(()=>evaluate(ui(after)+'?.value==="3.50"'),'read original 3.5s');
      await mouseClick(button('增加 间隔'));
    }else{
      await navigate(5);
      await hit('activate Home',tab('开始'));
      const shape=page(5)+' [data-slide-shape="'+input.shapeId+'"]';
      const editor=shape+' [data-slide-inline-editor]';
      await delay(350);
      await mouseClick(shape+' [data-slide-text-offset="0"]');
      if(!await evaluate('Boolean('+ui(editor)+')'))await key('F2',113);
      await until(()=>evaluate('Boolean('+ui(editor)+')'),'enter the original timing target');
      await evaluate(selectSlideText(ui(editor),0,input.text.length));
      assert.equal(await evaluate('getSelection().toString()'),input.text);
      if(action==='title')await call('Input.insertText',{text:timedState(true).text});
      else await hit('italicise the original title',button('斜体'));
      await commitSlideText(ctx);
    }
    await verify(true);
    for(const [command,changed] of [['撤销',false],['重做',true]]){
      await hit(command,'.office-quick-actions button[aria-label="'+command+'"]:not(:disabled)');
      await verify(changed);
    }
    await saveAndReopen(before);
    await edit();
  }
  const result=await proof(true);
  const after=inspectTimedParts(readFileSync(getPath()),result,before);
  const source=process.env.MOKREW_PPTX_EXTERNAL_SOURCE;
  if(source)assert.equal(inspectTimedParts(readFileSync(source),input).sha256,before.sha256);
  const playback=[];
  const store=()=>{
    if(!savedChecklistSamples)return;
    copyFileSync(getPath(),join(savedChecklistSamples,'handoff.pptx'));
    writeFileSync(join(savedChecklistSamples,'handoff.json'),JSON.stringify({before,history,after,action,playback},null,2)+'\n');
  };
  store();
  await walkTimedShow(ctx,result,playback,store);
  if(result.missingEffects)console.warn('P095 compatibility incomplete. External removed timing nodes and shape targets before this handoff.');
  if(result.unavailable.length)console.warn('P095 contains unavailable effects:',result.unavailable);
  passed('PPTX P095 editor, saved file, media and slide walk. Compatibility tracked separately.');
}

export async function walkTimedShow(ctx,result,playback=[],store=()=>{}){
  const {call,hit,evaluate,ui,mouseClick,until}=ctx;
  const key=async (key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  await hit('activate presentation tab',tab('放映'));
  await hit('start presentation',button('从头放映'));
  let at=performance.now();
  for(const [position,id] of result.order.entries()){
    const n=position+1;
    await until(()=>evaluate(ui(stage)+'?.dataset.slideId==="'+id+'"'),'display slide '+n);
    const now=performance.now();
    const row={page:n,id,elapsedMs:Math.round(now-at)};
    at=now;
    playback.push(row);
    console.log('P095 visible',n,id,row.elapsedMs);
    if(n===3)assert.ok(row.elapsedMs>=result.advance-200&&row.elapsedMs<result.advance+2500);
    if(n===5){
      const audio=show+' audio.office-slideshow-transition-audio';
      const media=stage+' [data-presentation-shape="99"]';
      const video=media+' video';
      row.audio=await until(()=>evaluate(`(() => {
        const audio=${ui(audio)};
        return audio&&!audio.paused&&audio.currentTime>.02&&audio.loop&&{time:audio.currentTime,loop:audio.loop};
      })()`),'play the embedded looping transition cue');
      await delay(810);
      assert.equal(await evaluate('Boolean('+ui(stage+' [data-presentation-shape="97"] .office-chart')+')'),true);
      assert.equal(await evaluate(ui(stage+' [data-presentation-shape="2"]')+'.textContent.includes('+JSON.stringify(result.text)+')'),true);
      const play=media+' .office-slide-play[aria-label="播放媒体"]';
      await until(()=>evaluate('Boolean('+ui(play)+')'),'embedded media control');
      await mouseClick(play);
      row.video=await until(()=>evaluate(`(() => {
        const v=${ui(video)};
        return v&&v.videoWidth>0&&v.currentTime>.04&&{width:v.videoWidth,height:v.videoHeight,time:v.currentTime};
      })()`),'decode saved video');
      row.maximized=await evaluate('Boolean('+ui(stage+' .slide-media-maximized')+')');
      if(row.maximized){
        await key('Escape',27);
        await until(()=>evaluate(ui(stage)+'?.dataset.slideId==="'+id+'"&&!'+ui(stage+' .slide-media-maximized')),'exit the movie only');
      }
      row.animation=[];
      row.timingOnly=[];
      row.unavailable=result.unavailable;
      for(const [animationId,target,preset] of result.cues){
        const unavailable=result.unavailable.includes(animationId);
        const timed=animationId==='19'&&preset==='change-fill-color'&&unavailable;
        if(unavailable&&!timed)continue;
        // PageDown advances the show even when the movie owns arrow keys.
        await key('PageDown',34);
        const timing=await until(()=>evaluate(`(() => {
          const node=${ui(stage+' [data-presentation-shape="'+target+'"]')};
          const a=node?.getAnimations({subtree:true}).find(a=>a.playState==='running'&&a.effect.getTiming().duration===400);
          return a&&{...a.effect.getTiming(),frames:a.effect.getKeyframes().map(frame=>
            Object.fromEntries(Object.entries(frame).filter(([k])=>!['offset','computedOffset','easing','composite'].includes(k))))};
        })()`),'run '+preset+' for 400 ms');
        if(timed){
          // This fixture has a click interval and no underlying color behavior.
          assert.deepEqual(timing.frames,[{},{}]);
          row.timingOnly.push({animationId,target,preset,timing});
        }else{
          assert.ok(['fade','fade-out'].includes(preset));
          timing.opacity=timing.frames.map(f=>Number(f.opacity));
          assert.deepEqual(timing.opacity,preset==='fade'?[0,1]:[1,0]);
          row.animation.push({animationId,target,preset,timing});
        }
        await delay(450);
      }
    }
    store();
    if(n===2)continue;
    if(n<25){
      await delay(1000);
      if(n>=5)await key('PageDown',34);
      else await mouseClick(next);
    }
  }
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(show)),'finish complete presentation');
  assert.equal(playback.length,25);
  return playback;
}
