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
import { writeFileSync, copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';

const sourceName = 'pptx-69-image-only-shoreline-report.pptx';
const page = index => '.office-workspace .office-center .document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const chrome = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const witness = 'pptx-25-picture-sources-and-vector-graphics.pptx';
export const pptxImageOnlyFixtures = [sourceName, witness];

export async function checkPptxImageOnlyDesktop(context) {
  const { call, openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until, passed,
    toggleMax, project, savedChecklistSamples } = context;
  const image = index => until(() => evaluate(`(() => {
    const target = ${ui(page(index))};
    const image = target?.querySelector('img');
    return image && image.naturalWidth > 0 && image.naturalHeight > 0 && image.getBoundingClientRect().width > 0;
  })()`), 'decode the complete authored image on native page ' + index);
  const zoom = chrome + ' .slide-zoom-controls input[data-zoom]';
  const seek = async index => {
    await valueOf(chrome + ' input[aria-label="页码"]', String(index));
    await image(index);
    await until(() => evaluate(ui(chrome + ' input[aria-label="页码"]') + '?.value === ' + JSON.stringify(String(index))),
      'jump to the requested page in the native reader');
  };
  const capture = async index => {
    await seek(index);
    await evaluate(ui(page(index)) + '.scrollIntoView({block:"nearest"})');
    const clip = await until(() => evaluate(`(() => {
      const area = ${ui(page(index))}.getBoundingClientRect();
      const view = ${ui('.office-workspace .office-center .document-body')}.getBoundingClientRect();
      if (area.top < view.top - 1 || area.bottom > view.bottom + 1) return;
      return {x: Math.round(area.left) + 6, y: Math.round(area.top) + 6,
        width: Math.floor(area.width) - 12, height: Math.floor(area.height) - 12, scale: 1};
    })()`), 'display the complete slide surface in the viewport');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    const { data } = await call('Page.captureScreenshot', { format: 'png', clip, captureBeyondViewport: true, fromSurface: true });
    const shown = await loadImage(Buffer.from(data, 'base64'));
    const canvas = createCanvas(clip.width, clip.height);
    const draw = canvas.getContext('2d');
    draw.drawImage(shown, 0, 0);
    const geometry = await evaluate(`(() => {
      const surface = ${ui(page(index))};
      const slide = surface.getBoundingClientRect(), image = surface.querySelector('img').getBoundingClientRect();
      return [image.left-slide.left, image.top-slide.top, image.width, image.height].map(value => Math.round(value*100)/100);
    })()`);
    return { width: clip.width, height: clip.height, geometry, pixels: Buffer.from(draw.getImageData(0, 0, clip.width, clip.height).data) };
  };

  // Some copies of 69 carry two independent PNG parts with identical bytes.
  // Compare the original in the core test, and use a distinct second resource
  // in an isolated derivative for the desktop's wrong-page pixel assertion.
  let file = sourceName;
  const parts = unzipSync(readFileSync(join(project, sourceName)));
  if (Buffer.from(parts['ppt/media/image.png']).equals(parts['ppt/media/image2.png'])) {
    file = 'pptx-69-distinct-image-sources.pptx';
    parts['ppt/media/image2.png'] = unzipSync(readFileSync(join(project,witness)))['ppt/media/route-fallback.png'];
    assert.ok(parts['ppt/media/image2.png']?.length);
    writeFileSync(join(project,file),zipSync(parts),{ flag:'wx' });
  }
  await resize(1560, 975);
  await openOffice(file, page(1));
  await image(1);
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(page(1) + ' [data-slide-text-object]') + ').length'), 1);
  await valueOf(zoom, '50%');
  await hit('show all pages in the native continuous reader', chrome + ' button[aria-label="连续查看"]');
  const continuous = [await capture(1), await capture(2)];
  assert.notDeepEqual(continuous[0].pixels, continuous[1].pixels, 'Different source photos produce different painted canvases');
  await shot('checklist-pptx-69-continuous-image-only');
  await hit('switch the same native document to a single page', chrome + ' button[aria-label="单页查看"]');
  for (let index = 1; index <= 2; index++) {
    const received = await capture(index);
    const reference = continuous[index - 1];
    assert.deepEqual([received.width, received.height, received.geometry], [reference.width, reference.height, reference.geometry]);
    let total = 0, close = 0;
    for (let channel = 0; channel < received.pixels.length; channel++) {
      const difference = Math.abs(received.pixels[channel] - reference.pixels[channel]);
      total += difference;
      if (difference <= 4) close++;
    }
    const mean = total / received.pixels.length;
    const agreement = close / received.pixels.length;
    assert.ok(mean <= .75 && agreement >= .985, 'Matching visual content, slide ' + index + ' · mean ' + mean + ' · agreement ' + agreement);
    console.log('PPTX native preview comparisons ' + index + ' mean ' + mean + ' agreement ' + agreement);

  }
  await shot('checklist-pptx-69-single-page-image-only');

  const before = unzipSync(readFileSync(join(project, file)));
  await hit('edit the actual image-only presentation', '.document-mode[aria-label="编辑"]');
  await hit('show the true slide design tools', ribbon + ' [role=tab][aria-label="设计"]');
  await valueOf(ribbon + ' input[aria-label="背景颜色"]', '#d9eee7');
  await until(() => evaluate(`getComputedStyle(${ui(page(2))}).backgroundColor === "rgb(217, 238, 231)"`), 'paint the native revision behind the source image');
  await image(2);
  await saveDocument();
  const bytes = readFileSync(join(project, file));
  const after = unzipSync(bytes);
  for (const path of Object.keys(before)) if (path !== 'ppt/slides/slide2.xml') assert.deepEqual(after[path], before[path], path);
  await reopenSavedOffice(file, page(1));
  await image(1);
  await seek(2);
  await until(() => evaluate(`getComputedStyle(${ui(page(2))}).backgroundColor === "rgb(217, 238, 231)"`), 'reopen the native colour and unmodified photo');
  await shot('checklist-pptx-69-image-only-native-reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'comparison-69-image-only-native-edit-reopened.pptx'));
  }
  passed('PPTX-V019','PPTX-V139');
  await toggleMax(false);
}
