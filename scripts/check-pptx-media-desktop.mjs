import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-55-audio-video-captions.pptx';
const videoName = 'pptx-55-replacement-local.webm';
const posterName = 'pptx-55-replacement-poster.png';
const captionName = 'pptx-55-harbor-english.vtt';
const audioName = 'pptx-53-harbor-cue.wav';
export const pptxMediaFixtures = [name, videoName, posterName, captionName, audioName];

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
    await hit('show the media playback ribbon for ' + id, tab('媒体播放'));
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
  await hit('exit the slide with the inserted media', dialog + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-55-media-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  passed('PPTX-R058', 'PPTX-R059', 'PPTX-R060', 'PPTX-R061',
    'PPTX-E293', 'PPTX-E294', 'PPTX-E295', 'PPTX-E296', 'PPTX-E297', 'PPTX-E298', 'PPTX-E299', 'PPTX-E300', 'PPTX-E301', 'PPTX-E355');
}
