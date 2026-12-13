import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-78-narration-and-saved-timings.pptx';
const audio = 'pptx-53-harbor-cue.wav';
const canvas = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const playing = stage + ' [data-presentation-shape="91"] audio';
const visibleForm = '.form-popover form';
export const pptxNarrationVideoFixtures = [name, audio];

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
    await until(() => existsSync(video), 'download the video generated from the saved page timings', 35_000);
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const probe = JSON.parse(execFileSync('ffprobe', ['-v', 'error', '-show_packets', '-show_format', '-show_streams', '-of', 'json', video], { encoding: 'utf8' }));
  assert.deepEqual(probe.packets.map(frame => Number(frame.pts_time)), [0, 3.5, 4.8, 7.0]);
  assert.deepEqual(probe.packets.map(frame => Number(frame.duration_time)), [3.5, 1.3, 2.2, .8]);
  assert.equal(Number(probe.format.duration), 7.8);
  assert.deepEqual(probe.streams.map(stream => [stream.width, stream.height]), [[1920, 1080]]);
  const fingerprints = execFileSync('ffmpeg', ['-v', 'error', '-i', video, '-fps_mode', 'passthrough', '-f', 'framemd5', '-'], { encoding: 'utf8' })
    .split('\n').filter(line => line && !line.startsWith('#')).map(line => line.split(',').at(-1).trim());
  assert.equal(fingerprints.length, 4);
  assert.equal(new Set(fingerprints).size, 4, 'each timed page depicts a different rendered slide');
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
}
