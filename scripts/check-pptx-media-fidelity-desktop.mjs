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

const name = 'pptx-102-native-media-source-timing-and-tracks.pptx';
export const pptxMediaFidelityFixtures = ['regressions/' + name];
const surface = '.document-body .slide-surface';
const first = surface + '[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const frame = id => `${first} [data-slide-text-object="slide:${id}"]`;
const video = frame('90') + ' video';
const audio = frame('91') + ' audio';
const start = .18;
const tail = 2.12;
const closeTo = (actual, expected, tolerance = .002) =>
  assert.ok(Math.abs(actual - expected) <= tolerance, `Expected ${actual} to be near ${expected}`);

export async function checkPptxMediaFidelityDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, waitForForm } = context;
  const filename = join(project, name);
  const source = unzipSync(readFileSync(filename));
  const playControl = id => frame(id) + ' button[aria-label="播放媒体"]:not(:disabled)';
  const clickPlay = async id => {
    const selector = playControl(id);
    await until(() => evaluate(`Boolean(${ui(selector)})`), 'wait for the native media play button');
    await evaluate(`void ${ui(selector)}.scrollIntoView({ block: 'center', inline: 'nearest' })`);
    await until(() => evaluate(`(() => {
      const button = ${ui(selector)};
      const box = button?.getBoundingClientRect();
      return box && button.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2));
    })()`), 'scroll the media play button into the visible canvas');
    await mouseClick(selector);
  };
  const projection = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.presentation.slides[0];
  const capture = (label, payload) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-102-' + label + '.json'), JSON.stringify(payload, null, 2) + '\n');
  };
  const readVideo = () => evaluate(`(() => {
    const node = ${ui(video)};
    if (!node) return undefined;
    const track = node.textTracks[0];
    return {
      paused: node.paused, ended: node.ended, time: node.currentTime, duration: node.duration,
      decodedWidth: node.videoWidth, decodedHeight: node.videoHeight, volume: node.volume, muted: node.muted,
      loop: node.loop, hasLocalBlob: node.currentSrc.startsWith('blob:'), trackCount: node.textTracks.length,
      track: track && { label: track.label, language: track.language, mode: track.mode,
        text: track.activeCues?.[0]?.text, cueCount: track.cues?.length },
      seeks: window.nativeMediaFidelityTrace,
    };
  })()`);
  const readAudio = () => evaluate(`(() => {
    const node = ${ui(audio)};
    return node && { time: node.currentTime, paused: node.paused, volume: node.volume, muted: node.muted,
      readyState: node.readyState, autoplay: node.autoplay, loop: node.loop, hasLocalBlob: node.currentSrc.startsWith('blob:') };
  })()`);
  const playVideo = async (label, volume) => {
    await until(() => evaluate(`Boolean(${ui(playControl('90'))})`), 'authored video waits for a user click');
    assert.equal(await evaluate(`Boolean(${ui(video)})`), false);
    await evaluate('void (window.nativeMediaFidelityTrace.length = 0)');
    await clickPlay('90');
    await until(async () => {
      const state = await readVideo();
      return state?.decodedWidth > 0 && !state.paused && state.track?.text === '四号闸口可以通过。';
    }, 'decode embedded video pixels and show active caption ' + label);
    const playing = await readVideo();
    assert.ok(playing.hasLocalBlob && playing.decodedHeight > 0);
    assert.equal(playing.loop, false);
    assert.equal(playing.muted, true);
    closeTo(playing.volume, volume, .0001);
    closeTo(playing.duration, 3.2);
    assert.equal(playing.trackCount, 1);
    assert.deepEqual(playing.track, {
      label: '巡查字幕', language: 'zh-CN', mode: 'showing', text: '四号闸口可以通过。', cueCount: 1,
    });
    await shot('pptx-102-caption-' + label);
    await until(async () => {
      const state = await readVideo();
      return state?.paused && state.seeks.length === 3;
    }, 'the video stops after exactly two authored passes ' + label);
    const stopped = await readVideo();
    assert.equal(stopped.ended, false);
    closeTo(stopped.time, start);
    assert.ok(stopped.seeks[0].before < start);
    for (const event of stopped.seeks) closeTo(event.after, start);
    for (const event of stopped.seeks.slice(1)) closeTo(event.before, stopped.duration - tail, .065);
    await delay(250);
    const afterWait = await readVideo();
    assert.equal(afterWait.paused, true);
    assert.deepEqual(afterWait.seeks, stopped.seeks);
    return { playing, stopped };
  };

  await resize(1540, 960);
  await openOffice(name, surface);
  await evaluate(`(() => {
    const prototype = HTMLMediaElement.prototype;
    const descriptor = Object.getOwnPropertyDescriptor(prototype, 'currentTime');
    window.nativeMediaFidelityTrace = [];
    Object.defineProperty(prototype, 'currentTime', { ...descriptor, set(value) {
      if (this.getAttribute('aria-label') === 'Inspection walk-through')
        window.nativeMediaFidelityTrace.push({ before: descriptor.get.call(this), after: value });
      return descriptor.set.call(this, value);
    } });
  })()`);
  const input = await playVideo('input', .48);
  assert.equal(await evaluate(`Boolean(${ui(audio)})`), false);
  await clickPlay('91');
  await until(async () => {
    const state = await readAudio();
    return state?.readyState >= 2 && !state.paused && state.time > .025;
  }, 'actual embedded audio plays after the default click');
  const audioDefaults = await readAudio();
  assert.ok(audioDefaults.hasLocalBlob);
  assert.equal(audioDefaults.volume, .5);
  assert.equal(audioDefaults.muted, false);
  assert.equal(audioDefaults.autoplay, false);
  assert.equal(audioDefaults.loop, false);

  await hit('switch to native presentation editing', '.document-mode[aria-label="编辑"]');
  await hit('select the video shape', first + ' [data-slide-shape="90"]');
  await hit('show the contextual media playback ribbon', ribbon + ' [role=tab][data-office-tab="media"]');
  await hit('open the attached video volume form', ribbon + ' [aria-label="音量与播放"]:not(:disabled)');
  const form = ui('.form-popover form');
  await evaluate(`(() => { const form = ${form}; form.querySelector('input').value = '27'; form.requestSubmit() })()`);
  await waitForForm();
  const live = (await projection()).elements.find(shape => shape.id === '90');
  assert.equal(live.playback.volume, 27);
  assert.equal(live.playback.repeatTimes, 2);
  assert.equal(live.activeMediaRelationshipId, 'rIdFixtureVideoExt');
  assert.equal(live.mediaCaptions[1].relationshipId, 'rIdLinkedTrack');
  await saveDocument();
  const saved = unzipSync(readFileSync(filename));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
  assert.deepEqual(Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(source[part])), ['ppt/slides/slide1.xml']);
  const nativeSlide = new TextDecoder().decode(saved['ppt/slides/slide1.xml']);
  assert.match(nativeSlide, /<p:cMediaNode vol="27000" mute="1"[^>]*><p:cTn id="2"[^>]*repeatCount="2000"/u);
  assert.match(nativeSlide, /<p14:trim st="0\.18s" end="2120000µs"\/>/u);
  if (savedChecklistSamples) copyFileSync(filename, join(savedChecklistSamples, 'pptx-102-desktop-volume-reopened.pptx'));
  await reopenSavedOffice(name, surface);
  const cold = (await projection()).elements.find(shape => shape.id === '90');
  assert.deepEqual(cold.playback, live.playback);
  assert.deepEqual(cold.mediaTrim, live.mediaTrim);
  assert.deepEqual(cold.mediaCaptions, live.mediaCaptions);
  const reopened = await playVideo('cold', .27);
  capture('actual-media', { input, audioDefaults, live, cold, reopened });
  passed('PPTX-P221', 'PPTX-P222', 'PPTX-P223', 'PPTX-P224', 'PPTX-P225', 'PPTX-P227');
}
