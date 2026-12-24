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
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'pptx-78-narration-and-saved-timings.pptx';
const audio = 'pptx-53-harbor-cue.wav';
const canvas = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const playing = stage + ' [data-presentation-shape="91"] audio';
const visibleForm = '.form-popover form';
const manual = 'pptx-55-audio-video-captions.pptx';
export const pptxNarrationVideoFixtures = [name, audio, manual];

export async function checkPptxNarrationVideoDesktop(context) {
  const { openOffice, reopenSavedOffice, resize, hit, until, evaluate, ui, saveDocument, passed,
    waitForForm, call, project, savedChecklistSamples, host, activeDocument, shot, toggleMax } = context;
  const part = 'ppt/media/harbor-cue.wav';
  const pathname = join(project, name);
  const original = unzipSync(readFileSync(pathname));
  const native = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const edit = () => hit('edit the presentation', '.document-mode[aria-label="编辑"]');
  const tab = label => hit('open the ' + label + ' ribbon', ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const tool = label => hit(label, ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const close = () => hit('leave the slideshow', show + ' button[aria-label="关闭"]');
  const currentStage = () => evaluate(ui(stage) + '?.dataset.slideId');
  const waitStage = id => until(async () => await currentStage() === id, 'show native slide ' + id);
  const showNarration = async enabled => {
    await tab('放映');
    await tool('设置放映');
    await evaluate(`(() => {
      const form = ${ui(visibleForm)};
      form.querySelector('select[aria-label="播放旁白"]').value = ${JSON.stringify(enabled ? 'yes' : 'no')};
      form.requestSubmit();
    })()`);
    await until(async () => (await native()).showProperties.showNarration === enabled, 'persist native narration setting');
    await waitForForm();
  };
  await resize(1536, 960);
  await openOffice(name, canvas);
  await edit();
  const deck = await native(), first = deck.slides[0], second = deck.slides[1];
  const asset = first.elements.find(item => item.id === '91');
  assert.equal(asset.resourceId, part);
  assert.deepEqual(asset.mediaTrim, { startMs: 620, endMs: 370 });
  assert.equal(asset.playback.startDelayMs, 330);
  const documentStatus = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const originalTiming = deck.slides.map(s => s.transition);
  const before = await documentStatus();
  await tab('放映');
  for (const retain of [false, true]) {
    await tool('排练计时');
    await waitStage(first.id);
    await hit('time a second slide', show + ' button[aria-label="下一页"]');
    await waitStage(second.id);
    if (retain) await hit('retain both rehearsal times as one transaction', show + ' button[aria-label="应用排练计时"]');
    else await close();
    await until(() => evaluate('!' + ui(show)), 'leave the rehearsal');
    if (retain) {
      const timings = (await native()).slides.map(s => s.transition);
      for (const i of [0,1]) {
        assert.ok(timings[i].advanceAfterMs > 0);
        assert.notEqual(timings[i].advanceAfterMs, originalTiming[i]?.advanceAfterMs);
      }
      assert.equal((await documentStatus()).cursor, before.cursor + 1);
      await hit('undo both rehearsed slides at once', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => (await documentStatus()).cursor === before.cursor, 'undo the timing batch');
    } else assert.equal((await documentStatus()).revision, before.revision);
    assert.equal((await documentStatus()).dirty, before.dirty);
    assert.deepEqual((await native()).slides.map(s => s.transition), originalTiming);
  }
  await showNarration(false);
  await tool('从头放映');
  await waitStage(first.id);
  assert.equal(await evaluate('Boolean(' + ui(stage + ' [data-presentation-shape="91"] .office-slide-play') + ')'), false);
  await close();
  await showNarration(true);
  await tool('从头放映');
  await waitStage(first.id);
  await evaluate(`(() => {const stage = ${ui(stage)}; window.mokrewShowTrace = {
    start: performance.now(), secondAt: null
  }; new MutationObserver((records, observer) => {
    const trace = window.mokrewShowTrace;
    if (stage.dataset.slideId === ${JSON.stringify(second.id)} && !trace.secondAt) trace.secondAt = performance.now();
    if (!stage.isConnected || trace.secondAt) observer.disconnect();
  }).observe(stage,{ attributes: true, attributeFilter: ['data-slide-id'] }) })()`);
  const sample = await until(() => evaluate(`(() => {
    const media = ${ui(playing)};
    if (!media || media.paused || media.readyState < 2 || media.currentTime < .62) return null;
    const trace = window.mokrewShowTrace;
    trace.audio = media;
    return { stamp: performance.now()-trace.start, sourceTime: media.currentTime, volume:media.volume, duration:media.duration };
  })()`), 'hear the timed narration from its trim offset');
  assert.ok(sample.stamp >= 200 && sample.stamp < 1600);
  assert.ok(sample.sourceTime >= .62 && sample.sourceTime <= 1.4);
  assert.ok(sample.duration > 3);
  assert.equal(sample.volume, 0.26);
  await shot('checklist-pptx-78-narration-playing');
  await waitStage(second.id);
  // A fade retains the outgoing surface until the transition finishes.
  // Its audio must stop at the advance, before the node is detached.
  assert.ok(await evaluate('window.mokrewShowTrace.audio.paused'));
  await until(() => evaluate('!window.mokrewShowTrace.audio.isConnected'), 'detach the outgoing narration after the transition');
  const advanced = await evaluate(`(() => {
    const trace = window.mokrewShowTrace;
    return { elapsed: trace.secondAt - trace.start, paused: trace.audio.paused, detached: !trace.audio.isConnected };
  })()`);
  assert.ok(advanced.elapsed > 3000 && advanced.elapsed < 4400, JSON.stringify(advanced));
  assert.ok(advanced.paused && advanced.detached, JSON.stringify(advanced));
  await close();
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.equal((await native()).showProperties.showNarration, true);
  assert.equal((await native()).slides[0].transition.advanceAfterMs, 3500);
  const output = savedChecklistSamples ?? join(project, 'pptx-proof');
  mkdirSync(output, { recursive: true });
  copyFileSync(pathname, join(output, 'pptx-78-narration-desktop-reopened.pptx'));
  writeFileSync(join(output, 'pptx-78-narration-timing.json'), JSON.stringify({ sample, advanced }, null, 2) + '\n');
  passed('PPTX-V136');

  await edit();
  await tab('工具');
  const video = join(output, 'pptx-78-narration-and-saved-timings.webm');
  await call('Page.setDownloadBehavior', { behavior:'allow', downloadPath: output });
  try {
    await tool('按换页计时导出视频');
    await evaluate(`(() => {const form = ${ui(visibleForm)};form.querySelector('input').value='2200';form.requestSubmit()})()`);
    const exported = await until(async () => {
      if (existsSync(video)) return 'downloaded';
      const error = await evaluate(`(() => {
        const alert = document.querySelector('.form-popover-error:not([hidden]), #notice:not([hidden])');
        return alert?.innerText || '';
      })()`);
      return error || false;
    }, 'download the video generated from the saved page timings', 35_000);
    assert.equal(exported, 'downloaded');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const probe = JSON.parse(execFileSync('ffprobe', ['-v', 'error', '-show_packets', '-show_format', '-show_streams', '-of', 'json', video], { encoding: 'utf8' }));
  const videoFrames = probe.packets.filter(p => p.codec_type === 'video');
  assert.equal(videoFrames.length, 234);
  assert.deepEqual(videoFrames.map(p => Number(p.pts_time)),
    Array.from({ length: 234 }, (_, index) => Math.round(index * 1000 / 30) / 1000));
  for (const time of [0, 3.5, 4.8, 7.0]) {
    assert.ok(videoFrames.some(frame => Number(frame.pts_time) === time && frame.flags.includes('K')), 'page keyframe ' + time);
  }
  assert.equal(Number(probe.format.duration), 7.8);
  assert.deepEqual(probe.streams.map(stream => stream.codec_name), ['vp8', 'opus']);
  assert.deepEqual([probe.streams[0].width, probe.streams[0].height], [1920, 1080]);
  assert.equal(Number(probe.streams[1].sample_rate), 48000);
  const fingerprints = execFileSync('ffmpeg', ['-loglevel', 'error', '-i', video, '-map', '0:v:0', '-fps_mode', 'passthrough',
    '-vf', 'scale=320:180', '-f', 'framemd5', '-'], { encoding: 'utf8' })
    .split('\n').filter(line => line && !line.startsWith('#')).map(line => line.split(',').at(-1).trim());
  assert.equal(fingerprints.length, 234);
  assert.equal(new Set([20, 125, 164, 226].map(index => fingerprints[index])).size, 4, 'four distinct stable slides');
  assert.ok(new Set(fingerprints.slice(105, 114)).size > 3, 'fade consists of multiple decoded frames');
  const samples = execFileSync('ffmpeg', ['-loglevel', 'error', '-i', video, '-map', '0:a:0', '-ac', '1',
    '-ar', '48000', '-f', 's16le', '-']);
  const peak = (start, end) => {
    let value = 0;
    for (let i = Math.round(start * 48000); i < Math.min(samples.length / 2, Math.round(end * 48000)); i++)
      value = Math.max(value, Math.abs(samples.readInt16LE(i * 2)));
    return value;
  };
  assert.equal(samples.length, 748800, 'Opus decodes to exactly 7.8 seconds at 48 kHz mono');
  assert.ok(peak(0, .29) < 20 && peak(.4, 1.4) > 100 && peak(3.6, 7.75) < 20, 'trimmed narration starts late and stops before slide two');
  writeFileSync(join(output, 'pptx-78-video-packet-timings.json'), JSON.stringify(probe, null, 2) + '\n');
  passed('PPTX-E350');

  await hit('select the slide’s source audio', canvas + ' [data-slide-shape="91"]');
  await tab('音频工具');
  await tool('替换音频');
  const picker = '.path-picker[open]';
  await hit('choose the replacement local WAV', picker + ' [data-path=' + JSON.stringify(join(project, audio)) + ']');
  await hit('accept the replacement WAV', picker + ' .path-picker-accept:not(:disabled)');
  const replaced = await until(async () => {
    const resource = (await native()).slides[0].elements.find(item => item.id === '91')?.resourceId;
    return resource !== part && resource;
  }, 'repoint the selected native media relationship');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.equal((await native()).slides[0].elements.find(item => item.id === '91').resourceId, replaced);
  const result = unzipSync(readFileSync(pathname));
  assert.deepEqual(result[part], original[part], 'the independent alias still resolves to its original stream');
  assert.deepEqual(Buffer.from(result[replaced]), readFileSync(join(project, audio)), 'new relationships resolve to the exact replacement file');
  const relations = Buffer.from(result['ppt/slides/_rels/slide1.xml.rels']).toString();
  assert.match(relations, /<Relationship Id="rIdHarborCue" [^>]*Target="\.\.\/media\/harbor-cue\.wav"/u);
  assert.equal((await host.runtime.dispatch('document.status', { id: await activeDocument() })).mode, 'read');
  copyFileSync(pathname, join(output, 'pptx-78-replaced-media-relationships-reopened.pptx'));
  passed('PPTX-E354');
  await toggleMax(false);
  await checkManualVideo(context, output);
}

async function checkManualVideo(context, output) {
  const { project, call, openOffice, until, host, activeDocument, evaluate, ui, hit, toggleMax } = context;
  const engine = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
  const { createPptxDocumentSession } = await import(pathToFileURL(engine));
  // The desktop runner copies its fixtures into an isolated temporary project.
  const local = join(project, manual);
  const author = createPptxDocumentSession(manual, readFileSync(local));
  author.apply({ kind: 'document.batch', commands: [
    { kind: 'presentation.setSlideHidden', slideId: '258', hidden: true },
    { kind: 'presentation.setSlideHidden', slideId: '259', hidden: true },
    { kind: 'presentation.addAnimation', slideId: '256', shapeId: '2', preset: 'fade', trigger: 'onClick', durationMs: 500 },
  ] });
  const source = Buffer.from(author.serialize());
  author.close();
  writeFileSync(local, source);
  await openOffice(manual, canvas);
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  if ((await status()).mode === 'read') await hit('enable editing for timed export', '.document-mode[aria-label="编辑"]');
  const before = await status();
  await hit('show local tools', ribbon + ' [role=tab][aria-label="工具"]');
  const video = join(output, manual.replace('.pptx', '.webm'));
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
  try {
    await hit('export page timeline', ribbon + ' button[aria-label="按换页计时导出视频"]');
    const submit = events => evaluate(`(() => {
      const form = ${ui(visibleForm)};
      form.querySelector('input').value = '1800';
      form.querySelector('select').value = '15';
      form.querySelector('textarea').value = ${JSON.stringify(events)};
      form.requestSubmit();
    })()`);
    await submit('');
    const notice = "document.querySelector('.form-popover-error:not([hidden]),#notice')?.textContent || ''";
    await until(() => evaluate('(' + notice + ').includes("点击时间")'), 'require explicit clicks before starting an export');
    assert.equal(existsSync(video), false);
    await submit('1 850\n1.90 100\n1.91 250');
    const result = await until(async () => {
      if (existsSync(video)) return 'complete';
      const error = await evaluate(notice);
      return error && !error.includes('点击时间') ? error : false;
    }, 'write decoded video, click effect, audio and push transition', 60000);
    assert.equal(result, 'complete');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const probe = JSON.parse(execFileSync('ffprobe', ['-v', 'error', '-show_packets', '-show_format', '-show_streams', '-of', 'json', video]));
  const frames = probe.packets.filter(p => p.codec_type === 'video');
  assert.equal(frames.length, 80);
  assert.deepEqual(frames.map(p => Number(p.pts_time)), Array.from({ length: 80 }, (_, i) => Math.round(i * 1000 / 15) / 1000));
  assert.ok(frames[0].flags.includes('K'));
  assert.equal(Number(probe.format.duration), 5.3);
  assert.equal(Number(frames[27].pts_time), 1.8);
  assert.ok(frames[27].flags.includes('K'));
  const decode = (x, y, w, h) => execFileSync('ffmpeg', ['-v', 'error', '-i', video, '-map', '0:v:0', '-vf',
    'crop=' + [w,h,x,y].join(':'), '-fps_mode', 'passthrough', '-f', 'framemd5', '-'], { encoding: 'utf8' })
    .split('\n').filter(line => line && !line.startsWith('#')).map(line => line.split(',').at(-1).trim());
  const title = decode(90, 68, 990, 176);
  assert.ok(new Set(title.slice(13, 21)).size >= 4, 'title changes during its scheduled fade');
  const movie = decode(1200, 450, 430, 220);
  assert.ok(new Set(movie.slice(12, 26)).size > 3, 'embedded movie advances on the first slide');
  const full = decode(0, 0, 1920, 1080);
  assert.equal(full.length, 80);
  assert.notEqual(full[0], full[79], 'first and final frames decode to different slides');
  assert.ok(new Set(full.slice(27, 38)).size > 5, 'push transition advances after 1800 ms');
  const decoded = execFileSync('ffmpeg', ['-v', 'error', '-i', video, '-map', '0:a', '-f', 's16le', '-']);
  assert.equal(decoded.length, 5300 * 96);
  assert.equal((await status()).revision, before.revision);
  assert.deepEqual(readFileSync(local), source);
  writeFileSync(join(output, 'pptx-55-manual-video.json'), JSON.stringify({ frames: frames.length, duration: probe.format.duration,
    originalRevision: before.revision, samples: decoded.length / 2, title, movie, full }, null, 2));
  await toggleMax(false);
}
const staticDeck='pptx-23-picture-editing-and-shared-assets.pptx';
export const fileVideoFixtures=[staticDeck];

export async function checkPptxFileVideoDesktop(ctx){
  const { openOffice,resize,hit,until,evaluate,ui,project,savedChecklistSamples,activeDocument,host,passed }=ctx;
  const original=readFileSync(join(project,staticDeck));
  const path=join(project,'published-video.webm');
  const menu=async()=>{
    await hit('open File',ribbon+' .office-file-menu');
    await hit('export video from File','[role=menuitem][aria-label="输出为视频"]');
    await until(()=>evaluate('Boolean('+ui(visibleForm)+')'),'video options');
  };
  const enter=()=>evaluate(`(()=>{
    const form=${ui(visibleForm)};
    form.querySelector('input').value='3000';
    form.querySelector('select').value='15';
    form.querySelectorAll('select')[1].value='posters';
    form.querySelector('input[aria-label*="保存路径"]').value=${JSON.stringify(path)};
  })()`);
  await resize(1670,1010);
  await openOffice(staticDeck,canvas);
  await hit('edit static deck','.document-mode[aria-label="编辑"]');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  await until(async()=>(await status()).mode==='edit','finish entering edit');
  const before=await status();
  await menu();await enter();
  await hit('cancel the video',visibleForm+' button[aria-label="取消"]');
  assert.ok(!existsSync(path));
  await menu();await enter();
  await evaluate(ui(visibleForm)+'.requestSubmit()');
  const result=await until(async()=>existsSync(path)?'saved':evaluate('document.querySelector(".form-popover-error:not([hidden]),#notice")?.textContent||""'),'actual video output',60000);
  assert.equal(result,'saved');
  const sample=await evaluate(`(async()=>{
    const player=document.createElement('video');
    player.muted=true;
    player.style.cssText="position:fixed;top:10px;left:10px;z-index:9000;width:320px;height:180px";
    const bytes=Uint8Array.from(atob(${JSON.stringify(readFileSync(path).toString('base64'))}),x=>x.charCodeAt(0));
    const url=URL.createObjectURL(new Blob([bytes],{type:'video/webm'}));
    player.src=url;document.body.append(player);
    try {
      const canvas=document.createElement('canvas');canvas.width=64;canvas.height=36;
      const ctx=canvas.getContext('2d',{willReadFrequently:true});
      const read=()=>{ctx.drawImage(player,0,0,64,36);return ctx.getImageData(0,0,64,36).data};
      const frames=[],start=performance.now();
      let original;
      const frame=(now,meta)=>{
        const pixels=read();original??=pixels;
        const difference=pixels.reduce((sum,v,i)=>sum+Math.abs(v-original[i]),0)/pixels.length;
        frames.push([meta.mediaTime,Math.round(now-start),difference]);
        if(!player.ended)player.requestVideoFrameCallback(frame);
      };
      player.requestVideoFrameCallback(frame);
      await player.play();
      await new Promise((ok,fail)=>{player.onended=ok;player.onerror=fail;setTimeout(()=>fail(new Error('playback timeout')),12000)});
      return {frames,elapsed:performance.now()-start,duration:player.duration,width:player.videoWidth,height:player.videoHeight};
    } finally {player.pause();player.remove();URL.revokeObjectURL(url)}
  })()`);
  assert.ok(Math.abs(sample.duration-6)<.1);
  assert.ok(sample.elapsed>=5700&&sample.elapsed<8000);
  const change=sample.frames.find(([,,value])=>value>5);
  assert.ok(change&&Math.abs(change[0]-3)<.2,JSON.stringify({change,frames:sample.frames.length}));
  assert.ok(sample.frames.some(([time,,value])=>time>5.5&&value>5));
  assert.equal((await status()).revision,before.revision);
  assert.deepEqual(readFileSync(join(project,staticDeck)),original);
  if(savedChecklistSamples){
    copyFileSync(path,join(savedChecklistSamples,'video.webm'));
    writeFileSync(join(savedChecklistSamples,'player.json'),JSON.stringify(sample,null,2)+'\n');
  }
  passed('U-A40 U-S28 File, cancelled and published WebM, actual playback clock and visible slide switch');
}
