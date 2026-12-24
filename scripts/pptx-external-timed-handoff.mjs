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
import { unzipSync } from 'fflate';

export const timingCase=process.env.MOKREW_PPTX_EXTERNAL_CASE==='P095';
export const timedSource='pptx-48-timing-contexts-and-transition-gallery.pptx';
const mokrewFirst=process.env.MOKREW_PPTX_EXTERNAL_TABLE==='1';
const second=process.env.MOKREW_PPTX_EXTERNAL_REOPEN==='1';
const resavedControl=process.env.MOKREW_PPTX_EXTERNAL_TIMING_CONTROL==='12.1.30324';
if(resavedControl)assert(timingCase && mokrewFirst && !second, 'Use the same title edit on the resaved control');
const copy=process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS==='1';
const title='Breakwater cue · blinds';
const suffix=' '+(mokrewFirst?copy?9512:9511:copy?9502:9501);
export const action=second?mokrewFirst?'italic':'verify':mokrewFirst?'title':'advance';
const order='push,push,morph,cut,blinds,checker,circle,comb,cover,cut,diamond,dissolve,fade,newsflash,plus,pull,push,random,randomBar,split,strips,wedge,wheel,wipe,zoom'.split(',');
export function timedState(changed){
  return {text:action==='title'&&!changed?title:title+suffix,
    italic:action==='verify'||action==='italic'&&changed,
    advance:second||action==='advance'&&changed?4500:3500};
}
export function timedCommand(state){
  const target={slideId:state.order[4],shapeId:state.shapeId};
  switch(action){
    case 'title':return {kind:'presentation.setShapeTextCharacters',...target,
      replacements:[{paragraphIndex:0,runIndex:0,expected:title,text:timedState(true).text}]};
    case 'italic':return {kind:'presentation.formatTextRange',...target,range:{start:0,end:state.text.length},style:{italic:true}};
    case 'advance':return {kind:'presentation.setSlideTransition',slideId:state.order[1],patch:true,transition:{advanceAfterMs:4500}};
    default:throw new Error('The final handoff is read-only');
  }
}
export async function readTimedHandoff(read,changed) {
  const expected=timedState(changed);
  const pages=(await read({scope:'slides',limit:50})).slides.items;
  assert.equal(pages.length,25);
  const order=pages.map(s=>s.slideId);
  const {slide,shapes}=await read({scope:'slide',page:5});
  assert.equal(slide.sourcePart,'ppt/slides/slide5.xml');
  const shapeId=shapes.items.find(obj=>obj.name==='title').shapeId;
  const target={slideId:slide.slideId,shapeId};
  const {paragraphs}=await read({scope:'text',...target,detail:true});
  assert.equal(paragraphs.items[0].text,expected.text);
  const runs=paragraphs.items[0].runs.items;
  assert.ok(runs.every(r=>r.bold===true&&Boolean(r.italic)===expected.italic));
  const {transition:clock}=await read({scope:'timing',page:2});
  assert.equal(clock.advanceAfterMs,expected.advance);
  assert.equal(clock.type,'push');
  assert.equal(clock.advanceOnClick,true);
  const {transition,timing,animations,playbackEffects,schedule}=await read({scope:'timing',page:5,limit:100,detail:true});
  assert.equal(transition.type,'blinds');
  assert.equal(transition.sound.loop,true);
  const cues=animations.items.map(a=>[a.id,a.targetShapeId,a.preset,a.trigger,a.durationMs]);
  const unavailable=playbackEffects.items.filter(effect=>effect.playback==='unavailable').map(effect=>effect.id);
  if(resavedControl){
    // The missing branch is itself the compatibility failure. Never infer
    // a replacement animation, even when the original target still exists.
    assert.equal(timing.total,1);
    assert.equal(schedule.total,0);
    assert.equal(playbackEffects.total,0);
    assert.equal(animations.total,0);
  }else if(action==='title'){
    assert.deepEqual(unavailable,['19']);
    assert.deepEqual(schedule.items.map(s=>[s.animationId,s.branch,s.enabled,s.playback,s.timingOnly,s.start,s.end]),[
      ['17','click:1',true,'direct',undefined,0,400],
      ['19','click:2',true,'unavailable',true,0,400],
      ['21','click:3',true,'direct',undefined,0,400],
    ]);
    assert.equal(playbackEffects.items[1].timingOnly,true);
    assert.equal(animations.items[1].color,undefined);
    assert.equal(timing.total,23);
    assert.deepEqual(cues,[['17',shapeId,'fade','onClick',400],['19',shapeId,'change-fill-color','onClick',400],
      ['21',shapeId,'fade-out','onClick',400]]);
  }
  // A External save may already have dropped the animation tree. Preserve the
  // measured state as a discrepancy, never infer success from missing effects.
  const missingEffects=timing.total!==23||cues.length!==3;
  const video=shapes.items.find(item=>item.type==='video');
  const chart=shapes.items.find(item=>item.type==='chart');
  const {shape:{media}}=await read({scope:'shape',page:5,shapeId:video.shapeId});
  assert.equal(media.source,'embedded');
  assert.equal(media.poster,'embedded');
  const series=[];
  for(const [seriesIndex,values] of [[42,38,50],[40,35,46]].entries()){
    const request={scope:'chart',page:5,shapeId:chart.shapeId,seriesIndex};
    const data=(await read(request)).chart;
    assert.deepEqual(data.series.points.items.map(p=>p.value),values);
    assert.equal(data.source.kind,'embedded');
    for(const [pointIndex,value] of values.entries()){
      const {pointSource}= (await read({...request,pointIndex})).chart;
      assert.equal(pointSource.matchesCache,true);
      assert.equal(pointSource.value,value);
    }
    series.push({name:data.series.name,values});
  }
  return {order,shapeId,...expected,clock,transition,cues,unavailable,schedule:schedule.items,timeNodes:timing.total,missingEffects,
    video:media.resourceId,poster:media.posterResourceId,series};
}
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export function inspectTimedParts(bytes,state,previous) {
  const parts=unzipSync(bytes);
  const keys=Object.keys(parts).filter(p=>!p.endsWith('/'));
  const hashes=Object.fromEntries(keys.map(name=>[name,hash(parts[name])]));
  if(resavedControl&&!previous)assert.equal(hash(bytes),'f1daf27fe7a5999f370373a246b2cdc1b7d828e81ad8fccbf6b13d64dbf2082b');
  const transitions=[];
  for(const [i,expected] of order.entries()){
    const xml=Buffer.from(parts['ppt/slides/slide'+(i+1)+'.xml']).toString();
    const names=[...xml.matchAll(/<p:transition\b[^>]*>\s*<(?:p|p\d+):([a-zA-Z0-9]+)/gu)].map(m=>m[1]);
    assert.ok(names.includes(expected),JSON.stringify({index:i+1,expected,names}));
    transitions.push(names);
  }
  const fifth=Buffer.from(parts['ppt/slides/slide5.xml']).toString();
  const counts={cTn:(fifth.match(/<p:cTn\b/gu)??[]).length,spTgt:(fifth.match(/<p:spTgt\b/gu)??[]).length};
  assert.equal(state.timeNodes,counts.cTn);
  assert.ok([state.video,state.poster,state.transition.sound.resourceId].every(name=>parts[name]?.length));
  const changed=previous&&[...new Set([...Object.keys(previous.hashes),...keys])].filter(p=>previous.hashes[p]!==hashes[p]).sort();
  if(changed){
    assert.deepEqual(changed,action==='verify'?[]:['ppt/slides/slide'+(action==='advance'?2:5)+'.xml']);
    assert.deepEqual(counts,previous.counts);
    assert.deepEqual(state.cues,previous.state.cues);
    assert.deepEqual(state.schedule,previous.state.schedule);
    assert.deepEqual(state.order,previous.state.order);
    assert.deepEqual(state.series,previous.state.series);
  }
  return {state,sha256:hash(bytes),transitions,counts,hashes,changed};
}
