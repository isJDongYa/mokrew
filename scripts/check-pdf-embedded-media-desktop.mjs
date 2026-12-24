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
import {copyFileSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const documentName='pdf-70-embedded-audio-and-video.pdf';
const video='clip-70-harbor.mp4';
const audio='clip-70-harbor.wav';
export const pdfEmbeddedMediaFixtures=[documentName,video,audio];

export async function checkPdfEmbeddedMediaDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,
  evaluate,until,shot,passed,hit,toggleMax,resize,project,savedChecklistSamples,ui}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const reading='.document-reading-controls:not([hidden]) ';
  const modal='.pdf-special-annotations[open]';
  const picker='.path-picker[open]';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const inspect=reading+button('媒体与印刷批注');
  const snapshot=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const choose=async (label,name)=>{
    await hit('choose '+label,ribbon+button(label));
    await hit('select real local media '+name,picker+' .path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await hit('confirm the media resource',picker+' '+button('确认'));
    await until(()=>evaluate('!'+ui(picker)),'close media file picker after native commit');
  };
  const rows=async()=> (await snapshot()).annotationIndex.map(annotation=>({rect:annotation.rect,
    asset:annotation.specialized?.renditions?.[0]?.rendition?.asset}));
  const frame=selector=>evaluate(`(() => {
    const player=${ui(selector)};
    if (!player || player.readyState<2 || player.videoWidth!==96 || player.videoHeight!==64) return false;
    const canvas=document.createElement('canvas'); canvas.width=96; canvas.height=64;
    const ctx=canvas.getContext('2d'); ctx.drawImage(player,0,0);
    const pixels=ctx.getImageData(0,0,96,64).data;
    let hash=0;
    for(let i=0;i<pixels.length;i+=4) hash=(Math.imul(31,hash)+pixels[i]) | 0;
    return {hash,time:player.currentTime,paused:player.paused,frames:player.getVideoPlaybackQuality().totalVideoFrames};
  })()`);
  async function selectPlayer(tag,name) {
    const control=modal+' button[data-pdf-media-name='+JSON.stringify(name)+']';
    await hit('request playback of '+name,control);
    const player=modal+' '+tag+'[aria-label='+JSON.stringify(name)+']';
    await until(()=>evaluate(`(() => {
      const player=${ui(player)};
      return !!player && player.readyState>=1 && player.duration>=2.9 && player.duration<=3.1 && player.paused && player.controls;
    })()`),'decode three seconds of embedded media without automatically starting it');
    const started=await evaluate(`${ui(player)}.play().then(() => true, error => String(error))`);
    assert.equal(started,true);
    return player;
  }

  await resize(1500,950);
  await openOffice(documentName,paper);
  assert.deepEqual(await rows(),[]);
  await hit('enter native PDF editing',button('编辑'));
  await hit('open PDF editing ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  await choose('嵌入视频',video);
  await choose('嵌入音频',audio);
  const before=await until(async()=>{
    const values=await rows();
    return values.length===2 && values.every(value=>value.asset?.playback?.resourceId) && values;
  },'render both authored native Screen annotations');
  assert.deepEqual(before.map(row=>row.asset.filename),[video,audio]);
  const pageView=await snapshot();
  assert.ok(pageView.pages[0].annotations.filter(value=>value.subtype==='Screen').every(value=>value.appearance.normal.length===1));
  await saveDocument();
  await reopenSavedOffice(documentName,paper);
  assert.deepEqual(await rows(),before);
  for(const [i,name] of [video,audio].entries()) {
    const data=await host.runtime.dispatch('document.resource',{id:await activeDocument(),resource:before[i].asset.playback.resourceId});
    assert.deepEqual(Buffer.from(data.base64,'base64'),readFileSync(join(project,name)));
  }
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const prior=await state(),poster=await snapshot();
  const visible=()=>evaluate(ui(paper)+'.toDataURL()');
  const painted=await visible();
  await hit('open media inspector from the read-only toolbar',inspect);
  assert.equal(await evaluate(`${ui(modal)}.querySelectorAll('video,audio').length`),0);
  const permission=modal+' input[aria-label="本次允许播放嵌入的音视频"]';
  await hit('deny playback for this window',permission);
  const blocked=modal+' button[data-pdf-media-name]:disabled';
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(blocked)+').length'),2);
  assert.equal(await evaluate(ui(modal)+".querySelectorAll('video,audio').length"),0);
  assert.equal(await visible(),painted);
  assert.deepEqual(await state(),prior);
  await shot('pdf-70-playback-denied');
  await hit('allow local playback again',permission);
  assert.equal(await evaluate(ui(modal)+".querySelectorAll('video,audio').length"),0);
  const videoPlayer=await selectPlayer('video',video);
  const first=await until(()=>frame(videoPlayer),'decode the first real video frame');
  const last=await until(async()=>{
    const result=await frame(videoPlayer);
    return result.time>0.45 && result.frames>=5 && result.hash!==first.hash && result;
  },'the native embedded video plays multiple distinct decoded frames');
  assert.equal(last.paused,false);
  console.log('decoded video frames',first,last);
  await shot('pdf-70-native-embedded-video-playing');
  await hit('revoke active playback',permission);
  await until(()=>evaluate('!'+ui(videoPlayer)),'remove active video');
  await hit('allow audio selection',permission);
  const audioPlayer=await selectPlayer('audio',audio);
  assert.equal(await evaluate(`Boolean(${ui(videoPlayer)})`),false);
  const progressed=await until(()=>evaluate(`(() => {
    const player=${ui(audioPlayer)};
    return player?.readyState>=2 && !player.paused && player.currentTime>0.45 && player.currentTime;
  })()`),'the embedded PCM audio decoder advances its actual playback clock');
  assert.ok(progressed>0.45);
  await shot('pdf-70-native-embedded-audio-playing');
  await hit('close media playback completely',modal+' '+button('关闭'));
  await until(()=>evaluate(`!${ui(modal)} && !${ui('.pdf-embedded-media-player')}`),'release media playback on closing the inspector');
  assert.equal(await visible(),painted);
  assert.deepEqual((await snapshot()).annotationIndex,poster.annotationIndex);
  assert.deepEqual(await state(),prior);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,documentName),join(savedChecklistSamples,'pdf-70-embedded-media-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-E101','PDF-E102','PDF-R076');
}
