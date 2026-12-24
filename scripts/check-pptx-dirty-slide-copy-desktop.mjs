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
import { copyFileSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const media = 'pptx-55-audio-video-captions.pptx';
const text = 'pptx-76-native-character-paint.pptx';
const notes = 'pptx-05-hidden-slides-and-notes.pptx';
const poster = 'pptx-55-replacement-poster.png';
export const pptxDirtySlideCopyFixtures = [media, text, notes, poster];

export async function checkPptxDirtySlideCopyDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, project, resize, shot, toggleMax, ui, until } = context;
  assert.ok(process.env.MOKREW_PPTX_COPY_SAVED, 'run the native dirty-copy suite and provide its artifacts directory');
  const witnesses = resolve(process.env.MOKREW_PPTX_COPY_SAVED);
  const open = async (fixture, output) => {
    const input = join(witnesses, output);
    copyFileSync(input, join(project, fixture));
    const digest = createHash('sha256').update(readFileSync(input)).digest('hex');
    console.log('Opening saved native copy ' + output + ' SHA-256 ' + digest);
    await openOffice(fixture, '.slide-surface');
    const editing=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).mode==='edit';
    if (!await editing()) await hit('enter the reopened presentation editor', 'button.document-mode[aria-label="编辑"]');
    await until(editing,'reopened presentation is editable');
  };
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const select = async name => {
    const number = (await view()).slides.findIndex(slide => slide.name === name) + 1;
    assert.ok(number, name);
    const nav = '.office-nav [data-slide-number="' + number + '"]';
    await hit('activate ' + name, nav);
    await until(() => evaluate(ui(nav) + '?.getAttribute("aria-current") === "page" && Boolean(' + ui(page(number)) + ')'), name);
    return number;
  };
  const tab = name => hit('open ' + name, '.document-ribbon [role=tab][aria-label=' + JSON.stringify(name) + ']');
  const action = name => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(name) + ']:not(:disabled)';

  await resize(1580, 970);
  await open(media, 'pptx-55-dirty-media-copied-and-reopened.pptx');
  const mediaPage = await select('MP4 at the second copy');
  const image = ui(page(mediaPage) + ' [data-slide-text-object="slide:90"] .office-slide-media-frame img');
  const witness = readFileSync(join(project, poster)).toString('base64');
  await until(() => evaluate(`(async () => {
    const actual = ${image};
    if (!actual?.naturalWidth || !actual.getBoundingClientRect().width) return false;
    const bytes = Uint8Array.from(atob(${JSON.stringify(witness)}), value => value.charCodeAt(0));
    const expected = await createImageBitmap(new Blob([bytes], { type: 'image/png' }));
    if (actual.naturalWidth !== expected.width || actual.naturalHeight !== expected.height) return false;
    const ctx = new OffscreenCanvas(expected.width, expected.height).getContext('2d', { willReadFrequently: true });
    const pixels = element => {
      ctx.clearRect(0, 0, expected.width, expected.height);
      ctx.drawImage(element, 0, 0);
      return ctx.getImageData(0, 0, expected.width, expected.height).data;
    };
    const match = pixels(expected);
    return pixels(actual).every((value, index) => value === match[index]);
  })()`), 'the chained copy renders the exact native poster pixels after its source was deleted');
  await shot('pptx-55-dirty-copy-reopened-poster');
  await tab('放映');
  await mouseClick(action('从当前页放映'));
  const show = '.office-slideshow[open]';
  const viewer = show + ' [data-presentation-shape="90"]';
  await hit('play the retained native local video in the copied slide', viewer + ' button[aria-label="播放媒体"]');
  const video = ui(viewer + ' video');
  await until(() => evaluate(video + '?.videoWidth > 0 && ' + video + '?.currentTime > .05'), 'the recompiled slide plays actual frames');
  const caption = ui(viewer + ' video track:last-child');
  await until(() => evaluate(`(() => {
    const track = ${caption};
    if (!track) return false;
    track.track.mode = 'showing';
    return track.readyState === 2 && track.track.label === 'Only on the chained copy'
      && track.track.cues?.[0]?.text === 'Gate four is clear.';
  })()`), 'the chained copy renders its independent WebVTT subtitle');
  await shot('pptx-55-dirty-copy-reopened-video-caption');
  await hit('exit native slideshow', show + ' button[aria-label="关闭"]');
  await toggleMax(false);

  await open(text, 'pptx-76-dirty-text-image-copied-and-reopened.pptx');
  const textPage = await select('Staged image with italic formatting');
  const glyphs = ui(page(textPage) + ' [data-slide-glyph-fill="image"]');
  await until(async () => {
    const bounds = await evaluate(`(() => {
      const node = ${glyphs};
      if (!node) return;
      const r = node.getBoundingClientRect();
      return [Math.max(0, r.left - 5), Math.max(0, r.top - 5), Math.min(innerWidth, r.right + 5), Math.min(innerHeight, r.bottom + 5)];
    })()`);
    if (!bounds || bounds[2] <= bounds[0] || bounds[3] <= bounds[1]) return false;
    const png = await call('Page.captureScreenshot', { format: 'png' });
    const image = await loadImage(Buffer.from(png.data, 'base64'));
    const context = createCanvas(image.width, image.height).getContext('2d');
    context.drawImage(image, 0, 0);
    const [x, y, right, bottom] = bounds;
    const pixels = context.getImageData(Math.ceil(x), Math.ceil(y), Math.floor(right - x), Math.floor(bottom - y)).data;
    const expected = [[21, 112, 82], [210, 82, 46]];
    const counts = [0, 0];
    for (let i = 0; i < pixels.length; i += 4) {
      expected.forEach((rgb, index) => {
        if (rgb.every((value, channel) => Math.abs(pixels[i + channel] - value) < 8)) counts[index] += 1;
      });
    }
    return counts.every(count => count > 30);
  }, 'the copied text-shaped mask paints both expected colors in the actual canvas after reopening');
  await shot('pptx-76-dirty-copy-reopened-image-glyphs');
  await toggleMax(false);

  await open(notes, 'pptx-05-dirty-notes-copied-and-reopened.pptx');
  await select('Copy of the original notes');
  await tab('视图');
  await hit('open the notes paper of the chained copy', action('备注页'));
  const dialog = '.office-slide-notes-page[open]';
  await until(() => evaluate(ui(dialog + ' .office-slide-notes-page-text') + '?.value === "Notes at the first source revision"'
    + ' && Boolean(' + ui(dialog + ' .slide-surface .slide-surface') + ')'), 'notes paper retains the source revision from the first copy');
  await shot('pptx-05-dirty-copy-reopened-notes');
  console.log('Verified saved dirty-slide copies in the desktop renderer: media frames, subtitle, poster, text image pixels and notes paper.');
}
