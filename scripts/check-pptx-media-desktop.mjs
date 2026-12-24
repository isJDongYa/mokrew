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
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const name = 'pptx-55-audio-video-captions.pptx';
const videoName = 'pptx-55-replacement-local.webm';
const posterName = 'pptx-55-replacement-poster.png';
const captionName = 'pptx-55-harbor-english.vtt';
const audioName = 'pptx-53-harbor-cue.wav';
export const pptxMediaFixtures = [name, videoName, posterName, captionName, audioName];
export const pptxMediaEditingFixtures = [name];

export async function checkPptxMediaEditingDesktop(context) {
  const { call, evaluate, hit, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until } = context;
  const { deck, status, drawing, open, edit, hitShape, history, nextFrame, painted, mouse, tab, tool, wait } = pptxGuideDesktopDriver(context);
  const canvas = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape = id => canvas + ' [data-slide-shape="' + id + '"]';
  const player = (id, tag) => shape(id) + ' .office-slide-media-frame > ' + tag;
  const controls = id => shape(id) + ' .office-slide-media-controls:not([hidden])';
  const slider = (id, name) => controls(id) + ' input[aria-label=' + JSON.stringify(name) + ']:not(:disabled)';
  const play = (id, name = '播放预览') => controls(id) + ' button[aria-label=' + JSON.stringify(name) + ']';
  const selected = id => wait(shape(id) + '.office-active-object', 'keep native media ' + id + ' selected');
  const select = async id => {
    const point = await hitShape(id);
    await mouse('mousePressed', point);
    await mouse('mouseReleased', point);
    await selected(id);
  };
  const fieldState = id => evaluate(`(() => {
    const media = ${ui(player(id, id === '90' ? 'video' : 'audio'))};
    return media && { duration: media.duration, time: media.currentTime, paused: media.paused, volume: media.volume,
      muted: media.muted, controls: media.controls };
  })()`);
  const key = async (key, code, virtual) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code, windowsVirtualKeyCode: virtual });
  };
  const dragRange = async (selector, from, to) => {
    const bounds = await evaluate(`${ui(selector)}.getBoundingClientRect().toJSON()`);
    const point = ratio => ({ x: bounds.x + bounds.width * ratio, y: bounds.y + bounds.height / 2 });
    await mouse('mousePressed', point(from));
    for (let index = 1; index <= 5; index++) await mouse('mouseMoved', point(from + (to - from) * index / 5));
    assert.equal(await evaluate(`Boolean(${ui('.office-slide-gesture-readout, .office-slide-marquee')})`), false);
    await mouse('mouseReleased', point(to));
    await nextFrame();
  };
  const navigate = async index => {
    const row = '.office-nav [data-slide-number="' + index + '"]';
    await mouseClick(row);
    await wait(row + '[aria-current="page"]', 'visit actual slide ' + index);
  };
  const native = join(project, name);
  const source = readFileSync(native);

  await resize(1660, 980);
  await open(name);
  const before = await status();
  const originalLayout = (await deck()).slides[0].layout.partPath;
  const originalVideo = await drawing('90');
  const originalAudio = await drawing('91');
  await select('90');
  const seek = slider('90', '播放进度');
  await wait(seek, 'read media metadata before starting the selected clip');
  assert.equal((await fieldState('90')).paused, true);
  assert.equal((await fieldState('90')).controls, false);
  assert.equal(await evaluate(`Boolean(${ui(controls('91'))})`), false);
  await dragRange(seek, .2, .74);
  const seeked = await until(async () => {
    const media = await fieldState('90');
    return media?.paused && media.time / media.duration > .61 && media.time / media.duration < .85 && media;
  }, 'seek the paused clip by dragging the actual timeline');
  assert.equal(await evaluate(`document.activeElement === ${ui(seek)}`), true);
  await key('ArrowLeft', 'ArrowLeft', 37);
  await until(async () => (await fieldState('90')).time < seeked.time, 'let the focused timeline consume the arrow key');
  await key('Escape', 'Escape', 27);
  assert.equal(await evaluate(`document.activeElement === ${ui(shape('90'))}`), true);
  const volume = slider('90', '预览音量');
  await dragRange(volume, .75, .34);
  const changedVolume = await fieldState('90');
  assert.ok(changedVolume.volume >= .18 && changedVolume.volume <= .43, JSON.stringify(changedVolume));
  assert.equal(changedVolume.muted, false);
  await key('ArrowRight', 'ArrowRight', 39);
  await until(async () => (await fieldState('90')).volume > changedVolume.volume, 'let the focused volume input consume ArrowRight');
  await mouseClick(play('90'));
  await until(async () => (await fieldState('90')).paused === false, 'play through the selected media preview button');
  await wait(play('90', '暂停预览'), 'expose the pause state to the keyboard');
  await key(' ', 'Space', 32);
  await until(async () => (await fieldState('90')).paused, 'pause the preview with Space while the preview button holds focus');
  await selected('90');
  assert.equal((await status()).revision, before.revision);
  assert.deepEqual((await drawing('90')).bounds, originalVideo.bounds);
  assert.deepEqual((await drawing('90')).playback, originalVideo.playback);
  await shot('pptx-095-video-preview-slider-and-resize-handles');
  await evaluate(`window.pptxVideoPreview = ${ui(player('90', 'video'))}`);
  await select('91');
  await until(() => evaluate('window.pptxVideoPreview.paused && !window.pptxVideoPreview.isConnected && !window.pptxVideoPreview.hasAttribute("src")'),
    'release the previous selected video preview');
  await wait(slider('91', '播放进度'), 'prepare the audio timeline when the audio icon is selected');
  await mouseClick(play('91'));
  await until(async () => (await fieldState('91')).paused === false, 'play the real audio resource');
  await evaluate(`window.pptxAudioPreview = ${ui(player('91', 'audio'))}`);
  await navigate(2);
  await until(() => evaluate('window.pptxAudioPreview.paused && !window.pptxAudioPreview.isConnected && !window.pptxAudioPreview.hasAttribute("src")'),
    'stop and release audio after switching slides');
  assert.equal((await status()).revision, before.revision);
  await navigate(1);
  await painted();
  await select('90');
  const handle = shape('90') + ' > .office-slide-resize-handles button[data-direction="se"]';
  await wait(handle, 'show the selected video corner handle');
  const corner = await mousePoint(handle);
  const moved = { x: corner.x + 45, y: corner.y + 32 };
  await mouse('mousePressed', corner);
  await mouse('mouseMoved', moved);
  await wait('.office-slide-gesture-readout', 'render the video size draft without writing to the presentation');
  assert.equal((await status()).revision, before.revision);
  assert.deepEqual((await drawing('90')).bounds, originalVideo.bounds);
  await mouse('mouseReleased', moved);
  const resized = await until(async () => {
    const bounds = (await drawing('90')).bounds;
    return bounds.width > originalVideo.bounds.width && bounds.height > originalVideo.bounds.height && bounds;
  }, 'commit the media resize through the native geometry');
  assert.equal((await status()).cursor, before.cursor + 1);
  for (const [label, expected] of [['撤销', originalVideo.bounds], ['重做', resized]]) {
    await history(label);
    await until(async () => JSON.stringify((await drawing('90')).bounds) === JSON.stringify(expected), label + ' the media size');
    await painted();
  }
  assert.deepEqual((await drawing('91')).bounds, originalAudio.bounds);
  assert.deepEqual((await drawing('90')).playback, originalVideo.playback);
  await select('90');
  await tab('插入');
  await tool('动作设置');
  const form = '.form-popover form';
  await wait(form + ' select', 'offer native media action on click');
  assert.deepEqual(await evaluate(`Array.from(${ui(form)}.querySelectorAll('select'), s =>
    !!s.querySelector('option[value="media"]'))`), [true, false]);
  await context.valueOf(form + ' select', 'media');
  await mouseClick(form + ' button[type="submit"]');
  await until(async () => (await drawing('90')).clickAction?.actionSetting?.kind === 'media',
    'apply a media click action using the action dialog');
  await painted();
  await saveDocument();
  const original = unzipSync(source), saved = unzipSync(readFileSync(native));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(original).filter(part => !Buffer.from(saved[part]).equals(Buffer.from(original[part]))), ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(name, canvas);
  assert.deepEqual((await drawing('90')).bounds, resized);
  assert.equal((await drawing('90')).clickAction.rawAction, 'ppaction://media');
  assert.deepEqual((await drawing('90')).playback, originalVideo.playback);
  assert.equal((await deck()).slides[0].layout.partPath, originalLayout);
  const slideSize = (await deck()).slideSize;
  await edit();
  await tab('放映');
  await tool('从当前页放映');
  const showPaper = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
  const showVideo = showPaper + ' [data-presentation-shape="90"]';
  await wait(showVideo, 'paint the resized media in an actual slideshow from the reopened file');
  const stage = await evaluate(`(() => {
    const slide = ${ui(showPaper)}.getBoundingClientRect();
    const video = ${ui(showVideo)}.getBoundingClientRect();
    return { width: video.width / slide.width, height: video.height / slide.height };
  })()`);
  assert.ok(Math.abs(stage.width - resized.width / slideSize.width) < .001, JSON.stringify(stage));
  assert.ok(Math.abs(stage.height - resized.height / slideSize.height) < .001, JSON.stringify(stage));
  const poster = await evaluate(`(() => {
    const region = ${ui(showVideo + ' .office-slide-media-frame')};
    const rect = region.getBoundingClientRect();
    const x = rect.left + rect.width * .2, y = rect.top + rect.height * .25;
    const target = document.elementFromPoint(x, y);
    return region.contains(target) && !target.closest('button') && {x,y};
  })()`);
  assert.ok(poster, 'click the poster outside the play button');
  await mouse('mousePressed', poster);
  await mouse('mouseReleased', poster);
  await until(() => evaluate(`${ui(showVideo + ' video')}?.videoWidth > 0 && ${ui(showVideo + ' video')}.currentTime > .04`),
    'decode the original resource at the resized audience geometry');
  await shot('pptx-095-reopened-video-resized-in-slideshow');
  if (savedChecklistSamples) {
    copyFileSync(native, join(savedChecklistSamples, 'pptx-095-media-resized-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-095-media-editing-proof.json'), JSON.stringify({
      seeked, changedVolume, resized, stage, originalLayout, original: originalVideo.bounds, previewRevision: before.revision,
    }, null, 2) + '\n');
  }
  await hit('close the audience presentation', '.office-slideshow[open] button[aria-label="关闭"]');
  passed('PPTX-095 selected video and audio editor controls, focused time and volume, native resize and reopened poster click playback');
}

export async function checkPptxMediaDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, activeDocument, resize, hit, mouseClick, ui, evaluate, until,
    call, shot, passed, waitForForm, host, project, savedChecklistSamples, toggleMax } = context;
  const ribbon = '.document-ribbon:not([hidden])';
  const canvas = '.document-body .slide-surface';
  const active = page => canvas + '[data-document-page="' + page + '"]:not([hidden])';
  const tab = title => ribbon + ' [role=tab][aria-label=' + JSON.stringify(title) + ']';
  const command = title => ribbon + ' [aria-label=' + JSON.stringify(title) + ']';
  const picker = '.path-picker[open]';
  const form = '.form-popover form';
  const original = unzipSync(readFileSync(join(project, name)));
  const edit = () => hit('open native editing mode', '.document-mode[aria-label="编辑"]');
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides;
  const openedShape = async id => (await read())[0].elements.find(shape => shape.id === id);
  const navigate = async index => {
    const row = '.office-nav [data-slide-number="' + index + '"]';
    await hit('open the selected slide', row);
    await until(() => evaluate('Boolean(' + ui(active(index)) + ') && ' + ui(row) + '?.getAttribute("aria-current") === "page"'),
      'draw the selected slides panel and its canvas');
  };
  const attach = async (label, filename, notice) => {
    await hit('select ' + label, command(label) + ':not(:disabled)');
    const row = picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project, filename)) + ']';
    await hit('choose local ' + filename, row);
    await hit('confirm the local file', picker + ' .path-picker-accept:not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), 'finish adding the local media resource');
    await until(notice, 'native AST contains the new resource');
  };
  const selectMedia = async id => {
    await hit('select the native media shape ' + id, active(1) + ' [data-slide-shape="' + id + '"]');
    await hit('show the media playback ribbon for ' + id, ribbon + ' [role=tab][data-office-tab=media]');
  };
  const configure = async (label, values, applied) => {
    await hit('open ' + label, command(label));
    await evaluate(`(() => {
      const editor = ${ui(form)};
      const fields = [...editor.querySelectorAll('select,input')];
      ${JSON.stringify(values)}.forEach((value, index) => { fields[index].value = value });
      editor.requestSubmit();
    })()`);
    await until(applied, 'adopt the native value for ' + label);
    await waitForForm();
  };
  const exists = where => evaluate('Boolean(' + ui(where) + ')');
  const pressSpace = async selector => {
    await evaluate(ui(selector) + '.focus()');
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: ' ', code: 'Space', windowsVirtualKeyCode: 32 });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: ' ', code: 'Space', windowsVirtualKeyCode: 32 });
  };

  await resize(1540, 960);
  await openOffice(name, canvas);
  await until(() => evaluate(ui(active(1)) + '?.textContent.includes("Harbor source and captions")'), 'original slide shows the source');
  await until(() => exists(active(1) + ' .office-slide-media-frame img'), 'read the original native poster');
  assert.equal((await openedShape('90')).mediaCaptions[0].relationshipId, 'rIdFixtureCaptions');
  await edit();
  await navigate(2);
  await hit('show the Insert toolbar', tab('插入'));
  await attach('视频', videoName, async () => (await read())[1].elements.some(shape => shape.mimeType === 'video/webm'));
  await hit('return from Video Tools to the Insert ribbon', tab('插入'));
  await attach('音频', audioName, async () => (await read())[1].elements.some(shape => shape.mimeType === 'audio/wav'));
  await navigate(1);
  await selectMedia('90');
  await attach('替换视频', videoName, async () => (await openedShape('90')).mimeType === 'video/webm');
  await attach('更换视频封面', posterName, async () => (await openedShape('90')).posterResourceId !== 'ppt/media/inspection-original.png');
  await attach('添加字幕', captionName, async () => (await openedShape('90')).mediaCaptions.length === 2);
  await configure('剪裁媒体', ['220', '150'], async () => (await openedShape('90')).mediaTrim?.startMs === 220);
  await configure('音量与播放', ['26', 'yes', 'yes'], async () => (await openedShape('90')).playback?.volume === 26);
  await configure('播放开始方式', ['auto', '220'], async () => (await openedShape('90')).playback?.autoplay === true);
  await selectMedia('91');
  await configure('音量与播放', ['34', 'yes', 'yes'], async () => (await openedShape('91')).playback?.volume === 34);
  await configure('播放开始方式', ['auto', '120'], async () => (await openedShape('91')).playback?.autoplay === true);
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, name)));
  const native = new TextDecoder().decode(saved['ppt/slides/slide1.xml']);
  assert.match(native, /<p173:track[^>]+label="pptx-55-harbor-english"/u);
  assert.match(native, /<p14:trim st="220" end="150"\/>/u);
  assert.match(native, /<p:cond delay="220"\/>/u);
  const tracks = Object.keys(saved).filter(key => key.endsWith('.vtt'));
  assert.equal(tracks.length, 2);
  assert.ok(tracks.some(key => Buffer.compare(saved[key], readFileSync(join(project, captionName))) === 0));
  assert.deepEqual(saved['ppt/slides/slide3.xml'], original['ppt/slides/slide3.xml']);

  await reopenSavedOffice(name, canvas);
  const reopenedPoster = active(1) + ' [data-slide-text-object="slide:90"] .office-slide-media-frame img';
  await until(() => evaluate(ui(reopenedPoster) + '?.naturalWidth > 0'), 'decode the replacement poster on native reopen');
  const posterBytes = readFileSync(join(project, posterName)).toString('base64');
  assert.equal(await evaluate(`(async () => {
    const actual = ${ui(reopenedPoster)};
    const bytes = Uint8Array.from(atob(${JSON.stringify(posterBytes)}), character => character.charCodeAt(0));
    const expected = await createImageBitmap(new Blob([bytes], { type: 'image/png' }));
    if (actual.naturalWidth !== expected.width || actual.naturalHeight !== expected.height) return false;
    const bounds = actual.getBoundingClientRect();
    if (bounds.width <= 0 || bounds.height <= 0) return false;
    const pixels = new OffscreenCanvas(expected.width, expected.height).getContext('2d', { willReadFrequently: true });
    const draw = image => {
      pixels.clearRect(0, 0, expected.width, expected.height);
      pixels.drawImage(image, 0, 0);
      return pixels.getImageData(0, 0, expected.width, expected.height).data;
    };
    const witness = draw(expected);
    return draw(actual).every((channel, index) => channel === witness[index]);
  })()`), true, 'the visible reopened poster matches the selected test1 image pixels');
  await shot('checklist-pptx-55-media-reopened-poster');
  assert.equal((await openedShape('90')).playback.startDelayMs, 220);
  assert.equal((await openedShape('91')).playback.startDelayMs, 120);
  await edit();
  await navigate(1);
  await hit('open the presentation toolbar', tab('放映'));
  await mouseClick(command('从当前页放映'));
  const dialog = '.office-slideshow[open]';
  const video = dialog + ' video[aria-label="Inspection walk-through"]';
  const audio = dialog + ' audio[aria-label="Harbor confirmation tone"]';
  await until(() => evaluate(ui(video) + '?.currentTime > .25'), 'the authored video starts and passes its trim point');
  await until(() => evaluate(`(() => {
    const tone = ${ui(audio)};
    return tone && !tone.paused && tone.loop && tone.readyState >= 2;
  })()`), 'the authored audio starts and loops');
  assert.equal(await evaluate(ui(video) + '.volume'), .26);
  assert.equal(await evaluate(ui(audio) + '.volume'), .34);
  await pressSpace(video);
  await until(() => evaluate(ui(video) + '.paused'), 'pause video through its keyboard controls');
  const held = await evaluate(ui(video) + '.currentTime');
  await pressSpace(video);
  await until(() => evaluate('!' + ui(video) + '.paused'), 'resume through the same control');
  await until(() => evaluate(ui(video) + '.currentTime > ' + Math.min(held + .035, 1.8)), 'resume from the paused position');
  await until(() => evaluate(`(() => {
    const track = ${ui(video + ' track:last-child')};
    if (!track) return false;
    track.track.mode = 'showing';
    return track.readyState === 2 && track.track.cues?.[0]?.text === 'Gate four is clear.';
  })()`), 'the replacement video loads the newly associated subtitle');
  await shot('checklist-pptx-55-native-video-audio-captions');
  const capturePlayers = () => evaluate(`window.pptxPreviousPlayers = [...document.querySelectorAll(
    ${JSON.stringify(dialog + ' .office-slide-media')})]; window.pptxPreviousPlayers.length`);
  const playersReleased = () => until(() => evaluate(`window.pptxPreviousPlayers.every(player =>
    player.paused && !player.hasAttribute('src') && !player.isConnected)`), 'release audio and video from the previous slideshow surface');
  assert.equal(await capturePlayers(), 2);
  await mouseClick(dialog + ' button[aria-label="下一页"]');
  await playersReleased();
  await hit('exit the slideshow', dialog + ' button[aria-label="关闭"]');

  const insertions = (await read())[1].elements.filter(shape => shape.mimeType === 'video/webm' || shape.mimeType === 'audio/wav');
  assert.deepEqual(insertions.map(shape => shape.type).sort(), ['audio', 'video']);
  await navigate(2);
  await mouseClick(command('从当前页放映'));
  for (const shape of insertions) {
    const object = dialog + ' [data-presentation-shape=' + JSON.stringify(shape.id) + ']';
    await hit('start inserted ' + shape.type + ' on the reopened slide', object + ' button[aria-label="播放媒体"]');
    const player = object + ' ' + shape.type;
    await until(() => evaluate(`(() => {
      const player = ${ui(player)};
      return player && player.readyState >= 2 && player.currentTime > .05
        && (player.tagName === 'AUDIO' || player.videoWidth > 0);
    })()`), 'decode and play the actual inserted ' + shape.type + ' on the reopened slide');
  }
  await shot('checklist-pptx-55-inserted-media-reopened');
  assert.equal(await capturePlayers(), 2);
  await hit('exit the slide with the inserted media', dialog + ' button[aria-label="关闭"]');
  await playersReleased();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-55-media-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  passed('PPTX-R058', 'PPTX-R059', 'PPTX-R060', 'PPTX-R061',
    'PPTX-E293', 'PPTX-E294', 'PPTX-E295', 'PPTX-E296', 'PPTX-E297', 'PPTX-E298', 'PPTX-E299', 'PPTX-E300', 'PPTX-E301', 'PPTX-E355');
}
