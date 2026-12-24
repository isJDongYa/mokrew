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
import { unzipSync } from 'fflate';

const name = 'pptx-106-legacy-wave-and-independent-media.pptx';
const videoFile = 'pptx-55-replacement-local.webm';
export const pptxMediaReplacementFixtures = ['regressions/' + name, videoFile];
const first = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const mediaTab = ribbon + ' [role=tab][data-office-tab="media"]';
const decode = bytes => Buffer.from(bytes).toString('utf8');

export async function checkPptxMediaReplacementDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until, waitForForm } = context;
  const path = join(project, name);
  const original = unzipSync(readFileSync(path));
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.presentation.slides[0].elements;
  const box = id => first + ' [data-slide-text-object="slide:' + id + '"]';
  const choose = async (label, selector) => {
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
    await evaluate(`void ${ui(selector)}.scrollIntoView({ block:'center', inline:'nearest' })`);
    await until(() => evaluate(`(() => {
      const target = ${ui(selector)};
      const r = target?.getBoundingClientRect();
      return r && target.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2));
    })()`), 'bring the media control into view');
    await mouseClick(selector);
  };
  const play = async (id, type, verify) => {
    await choose('locate the authored media play button', box(id) + ' button[aria-label="播放媒体"]:not(:disabled)');
    const selector = box(id) + ' ' + type;
    return until(async () => {
      const state = await evaluate(`(() => {
        const node = ${ui(selector)};
        return node && { time:node.currentTime, volume:node.volume, duration:node.duration, local:node.currentSrc.startsWith('blob:'),
          paused:node.paused, ready:node.readyState, width:node.videoWidth, height:node.videoHeight };
      })()`);
      return state?.ready >= 2 && !state.paused && state.local && verify(state) ? state : false;
    }, 'decode and play the real embedded ' + type);
  };
  const select = async id => {
    const selector = first + ' [data-slide-shape=' + JSON.stringify(id) + ']';
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), 'wait for the editable native media shape');
    await evaluate(`void ${ui(selector)}.scrollIntoView({ block:'center', inline:'nearest' })`);
    const point = await until(() => evaluate(`(() => {
      const shape = ${ui(selector)};
      if (!shape) return false;
      const r = shape.getBoundingClientRect();
      for (const [fx, fy] of [[.18,.20],[.80,.20],[.18,.80],[.80,.80]]) {
        const x = r.x + r.width * fx;
        const y = r.y + r.height * fy;
        const hit = document.elementFromPoint(x, y);
        if (hit && shape.contains(hit) && !hit.closest('button, video, audio')) return { x, y };
      }
      return false;
    })()`), 'pick a visible point away from playback controls');
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...point, button:'left', buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...point, button:'left', clickCount:1 });
    await until(() => evaluate(ui(selector) + '?.classList.contains("office-active-object")'), 'select the native media drawing');
  };

  await resize(1540, 960);
  await openOffice(name, first);
  const start = await play('91', 'audio', state => state.time > .025 && state.volume === .5);
  await hit('open native media editing', '.document-mode[aria-label="编辑"]');
  await select('90');
  await hit('show contextual media commands', mediaTab);
  await hit('replace the active video', ribbon + ' [aria-label="替换视频"]:not(:disabled)');
  const picker = '.path-picker[open]';
  await hit('choose the local WebM', picker + ' [data-path=' + JSON.stringify(join(project, videoFile)) + ']');
  await hit('accept the selected replacement', picker + ' .path-picker-accept:not(:disabled)');
  const live = await until(async () => {
    const model = (await read()).find(shape => shape.id === '90');
    return model?.mimeType === 'video/webm' && model;
  }, 'read the replacement from the unsaved AST');
  assert.equal(live.relationshipId, 'rIdFixtureVideo');
  assert.equal(live.activeMediaRelationshipId, 'rIdFixtureVideoExt');
  await until(() => evaluate('!' + ui(picker)), 'close the native media picker');
  await select('91');
  await hit('show contextual editing for the legacy WAV', mediaTab);
  await hit('open the native WAV playback options', ribbon + ' [aria-label="音量与播放"]:not(:disabled)');
  const form = ui('.form-popover form');
  await evaluate(`(() => { const form = ${form}; form.querySelector('input').value = '23'; form.requestSubmit() })()`);
  await waitForForm();
  assert.equal((await read()).find(shape => shape.id === '91').playback.volume, 23);
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Buffer.from(saved[live.resourceId]), readFileSync(join(project, videoFile)));
  assert.equal(saved['ppt/media/inspection-original.mp4'], undefined);
  assert.deepEqual(saved['ppt/media/harbor-cue.wav'], original['ppt/media/harbor-cue.wav']);
  const relations = decode(saved['ppt/slides/_rels/slide1.xml.rels']);
  assert.match(relations, /Id="rIdFixtureVideo"[^>]*Target="https:\/\/example\.invalid\/compatibility\.mp4"[^>]*TargetMode="External"/u);
  assert.match(relations, /Id="rIdFixtureVideoExt"[^>]*Target="[^"]+\.webm"/u);
  assert.match(decode(saved['ppt/slides/slide1.xml']), /<a:wavAudioFile r:embed="rIdFixtureAudio" name="harbor-cue\.wav"\s*\//u);

  await reopenSavedOffice(name, first);
  const cold = (await read()).find(shape => shape.id === '90');
  assert.equal(cold.resourceId, live.resourceId);
  assert.deepEqual(cold.mediaCaptions, live.mediaCaptions);
  assert.deepEqual(cold.mediaBookmarks, live.mediaBookmarks);
  const video = await play('90', 'video', state => state.width > 0 && state.height > 0 && Math.abs(state.duration - 2.8) < .01);
  await shot('pptx-106-replacement-video-decoding-after-cold-reopen');
  const wave = await play('91', 'audio', state => state.time > .025 && state.volume === .23);
  await shot('pptx-106-native-wave-volume-after-cold-reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path, join(savedChecklistSamples, 'pptx-106-media-replacement-desktop-cold.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-106-actual-replaced-media.json'),
      JSON.stringify({ start, video, wave, live, cold }, null, 2) + '\n');
  }
  passed('PPTX-E354');
}
