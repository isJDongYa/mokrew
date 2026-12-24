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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { unzipSync } from 'fflate';

const fixture = 'pptx-55-audio-video-captions.pptx';
export const pptxMediaTrimFixtures = [fixture];
const video = { id: '90', element: 'video', name: 'Inspection walk-through', startMs: 420, endMs: 550 };
const audio = { id: '91', element: 'audio', name: 'Harbor confirmation tone', startMs: 22, endMs: 46 };
const canvas = '.document-body .slide-surface';
const first = `${canvas}[data-document-page="1"]:not([hidden])`;
const frame = item => `${first} [data-slide-text-object="slide:${item.id}"]`;
const media = item => `${frame(item)} ${item.element}`;
const ribbon = '.document-ribbon:not([hidden])';
const trim = ({ startMs, endMs }) => ({ startMs, endMs });

export async function checkPptxMediaTrimDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, waitForForm } = context;
  const file = join(project, fixture);
  const model = async item => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.presentation.slides[0].elements.find(element => element.id === item.id);
  const edit = async () => {
    await hit('open native editing mode', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui(first + ' [data-slide-shape="90"]') + ' && '
      + ui('.document-mode[aria-label="只读"]:not([aria-busy])') + ')'), 'mount native media in the editable canvas');
  };
  const select = async item => {
    await hit('select the native ' + item.element, `${first} [data-slide-shape="${item.id}"]`);
    await hit('open media playback ribbon', ribbon + ' [role=tab][data-office-tab="media"]');
  };
  const configure = async (label, values, applied) => {
    await hit(label, `${ribbon} [aria-label=${JSON.stringify(label)}]:not(:disabled)`);
    const editor = ui('.form-popover form');
    await evaluate(`(() => {
      const form = ${editor};
      [...form.querySelectorAll('select,input')].forEach((field,index) => { field.value = ${JSON.stringify(values)}[index] });
      form.requestSubmit();
    })()`);
    await until(applied, 'apply native ' + label);
    await waitForForm();
  };
  const setTrim = item => configure('剪裁媒体', [item.startMs, item.endMs], async () => {
    const value = (await model(item)).mediaTrim;
    return value?.startMs === item.startMs && value.endMs === item.endMs;
  });
  const writtenSlide = (before, after, changedParts) => {
    assert.deepEqual(Object.keys(before).sort(), Object.keys(after).sort());
    assert.deepEqual(Object.keys(after).filter(part => Buffer.compare(before[part], after[part]) !== 0).sort(), changedParts);
    return Buffer.from(after['ppt/slides/slide1.xml']).toString();
  };
  const saveWitness = name => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, name));
  };
  const space = async selector => {
    await evaluate(`void ${ui(selector)}.focus()`);
    const key = { key: ' ', code: 'Space', windowsVirtualKeyCode: 32 };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...key });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...key });
  };
  const play = async (item, keyboard = false) => {
    const selector = `${frame(item)} button[aria-label="播放媒体"]:not(:disabled)`;
    await until(() => evaluate(`Boolean(${ui(selector)})`), 'play button for ' + item.name);
    await (keyboard ? space : mouseClick)(selector);
    await until(() => evaluate(`${ui(media(item))}?.readyState >= 2`), 'decode actual ' + item.name);
  };
  const readings = item => evaluate(`(() => {
    const node = ${ui(media(item))};
    return node && { paused: node.paused, ended: node.ended, currentTime: node.currentTime, duration: node.duration,
      seeking: node.seeking, decodedWidth: node.videoWidth,
      seeks: window.trimTrace.filter(entry => entry.player === node).map(({before, after}) => ({before, after})) };
  })()`);
  const boundary = (item, reading, index) => {
    const point = reading.seeks[index];
    const cutoff = reading.duration - item.endMs / 1000;
    assert.ok(Math.abs(point.after - item.startMs / 1000) < .001, JSON.stringify(reading));
    assert.ok(point.before >= cutoff - .003 && point.before < Math.min(cutoff + .055, reading.duration - .005), JSON.stringify(reading));
  };
  const opensAt = (item, reading) => {
    assert.ok(reading.seeks[0].before < item.startMs / 1000, JSON.stringify(reading));
    assert.ok(Math.abs(reading.seeks[0].after - item.startMs / 1000) < .001, JSON.stringify(reading));
    assert.equal(reading.ended, false);
  };

  await resize(1540, 960);
  await openOffice(fixture, canvas);
  await evaluate(`(() => {
    const prototype = HTMLMediaElement.prototype;
    const descriptor = Object.getOwnPropertyDescriptor(prototype, 'currentTime');
    window.trimTrace = [];
    Object.defineProperty(prototype, 'currentTime', { ...descriptor, set(value) {
      window.trimTrace.push({ player: this, before: descriptor.get.call(this), after: value });
      return descriptor.set.call(this, value);
    } });
  })()`);
  const original = unzipSync(readFileSync(file));
  await edit();
  await select(video);
  await setTrim(video);
  assert.deepEqual((await model(video)).mediaTrim, trim(video));
  await saveDocument();
  const firstSave = unzipSync(readFileSync(file));
  assert.match(writtenSlide(original, firstSave, ['ppt/slides/slide1.xml']), /<p14:trim st="420" end="550"\/>/u);
  saveWitness('pptx-55-trim-only-stopped.pptx');
  await reopenSavedOffice(fixture, canvas);
  assert.deepEqual((await model(video)).mediaTrim, trim(video));
  assert.equal((await model(video)).playback.loop, false);
  await play(video, true);
  await until(async () => (await readings(video))?.paused && (await readings(video)).seeks.length === 2, 'the native video stops at its trim boundary');
  const stopped = await readings(video);
  assert.ok(stopped.decodedWidth > 0);
  opensAt(video, stopped);
  boundary(video, stopped, 1);
  assert.ok(Math.abs(stopped.currentTime - video.startMs / 1000) < .01);
  await shot('checklist-pptx-e521-reopened-stop');

  await evaluate(`window.previousTrimPlayer = ${ui(media(video))}; void (window.previousTrimPlayer.currentTime = 1.3)`);
  await space(media(video));
  await until(async () => (await readings(video))?.paused === false, 'keyboard resumes the trimmed video');
  await edit();
  await until(() => evaluate('window.previousTrimPlayer.paused && !window.previousTrimPlayer.hasAttribute("src")'),
    'the retired canvas pauses and releases its media');
  await select(video);
  await configure('音量与播放', ['48', 'yes', 'yes'], async () => (await model(video)).playback.loop === true);
  await select(audio);
  await setTrim(audio);
  await saveDocument();
  const secondSave = unzipSync(readFileSync(file));
  saveWitness('pptx-55-trim-loop-and-audio-reopened.pptx');
  const relationships = 'ppt/slides/_rels/slide1.xml.rels';
  assert.match(writtenSlide(firstSave, secondSave, [relationships, 'ppt/slides/slide1.xml']), /<p14:trim st="22" end="46"\/>/u);
  assert.match(Buffer.from(secondSave[relationships]).toString(),
    /<Relationship Id="[^"]+" Type="http:\/\/schemas\.microsoft\.com\/office\/2007\/relationships\/media" Target="\.\.\/media\/harbor-cue\.wav"\/>/u);
  await reopenSavedOffice(fixture, canvas);
  assert.deepEqual((await model(video)).mediaTrim, trim(video));
  assert.deepEqual((await model(audio)).mediaTrim, trim(audio));
  assert.equal((await model(video)).playback.loop, true);
  await evaluate('void (window.trimTrace.length = 0)');
  await play(video);
  await until(async () => {
    const reading = await readings(video);
    return reading && reading.seeks.length >= 3 && !reading.paused && reading.currentTime > .46;
  }, 'the cold-reopened video plays at least two complete trimmed loops');
  const looped = await readings(video);
  opensAt(video, looped);
  boundary(video, looped, 1);
  boundary(video, looped, 2);
  await shot('checklist-pptx-e521-reopened-loop');

  await space(media(video));
  const cutoff = looped.duration - video.endMs / 1000;
  await evaluate(`void (${ui(media(video))}.currentTime = ${cutoff - .17})`);
  await until(async () => !(await readings(video)).seeking, 'complete a paused late seek');
  const held = await readings(video);
  await delay(320);
  assert.deepEqual(await readings(video), held, 'the paused player remains at the chosen seek position after its previous deadline');
  await evaluate(`void (${ui(media(video))}.playbackRate = 1.6)`);
  await space(media(video));
  await until(async () => (await readings(video)).seeks.length >= held.seeks.length + 1, 'the delayed seek and changed playback rate update the deadline');
  const late = await readings(video);
  assert.equal(late.paused, false);
  boundary(video, late, held.seeks.length);
  await space(media(video));
  await evaluate(`void (${ui(media(video))}.currentTime = ${cutoff + .2})`);
  await until(async () => {
    const reading = await readings(video);
    return reading.paused && !reading.seeking && Math.abs(reading.currentTime - video.startMs / 1000) < .01;
  }, 'a seek into the removed tail returns to the selected start without restarting paused playback');

  await play(audio);
  await until(async () => (await readings(audio))?.paused && (await readings(audio)).seeks.length >= 2,
    'the audio fallback stops at its trim boundary');
  const tone = await readings(audio);
  opensAt(audio, tone);
  boundary(audio, tone, 1);
  await shot('checklist-pptx-e521-reopened-audio');
  await edit();
  await play(video);
  await until(async () => (await readings(video))?.paused === false, 'the edit canvas is playing before its revision changes');
  await evaluate(`void (window.previousTrimPlayer = ${ui(media(video))})`);
  const revision = (await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision;
  await select(audio);
  await setTrim({ ...audio, startMs: 23 });
  assert.ok((await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision > revision);
  await until(() => evaluate('window.previousTrimPlayer.paused && !window.previousTrimPlayer.hasAttribute("src")'),
    'the superseded revision stops and releases the playing media');
  await select(video);
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const beforeCancel = await status();
  await hit('cancel video trim', ribbon + ' [aria-label="剪裁媒体"]:not(:disabled)');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    form.querySelector('input').value = '770';
    form.querySelector('input').focus();
  })()`);
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await waitForForm();
  assert.equal((await status()).revision, beforeCancel.revision);
  assert.deepEqual((await model(video)).mediaTrim, trim(video));
  const fromCue = { ...video, startMs: 770, endMs: 0 };
  await setTrim(fromCue);
  await saveDocument();
  const final = unzipSync(readFileSync(file));
  const film = 'ppt/media/inspection-original.mp4';
  assert.ok(final[film]?.length);
  assert.deepEqual(final[film], secondSave[film]);
  await reopenSavedOffice(fixture, canvas);
  assert.deepEqual((await model(video)).mediaTrim, trim(fromCue));
  await evaluate('void (window.trimTrace.length = 0)');
  await play(fromCue);
  await until(async () => (await readings(fromCue))?.seeks.length > 0, 'seek to the 770 ms cue');
  const cue = await readings(fromCue);
  opensAt(fromCue, cue);
  assert.equal(Math.round(cue.duration * 1000), 3200);
  assert.equal(Math.round(cue.duration * 1000) - fromCue.startMs - fromCue.endMs, 2430);
  const proof = { stopped, looped, held, late, tone, cue };
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-55-media-trim-desktop.json'), JSON.stringify(proof, null, 2) + '\n');
  console.log(JSON.stringify(proof));
  passed('PPTX-E521');
  await toggleMax(false);
}
