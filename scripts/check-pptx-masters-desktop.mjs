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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-40-master-colors-and-backgrounds.pptx';
export const pptxMastersFixtures = [name];

const page = index => `.document-body .slide-surface[data-document-page="${index}"]:not([hidden])`;
const shape = (index, key) => page(index) + ` .slide-shape[data-slide-text-object="${key}"]`;

export async function checkPptxMastersDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, valueOf, resize, shot,
    waitForForm, project, savedChecklistSamples, passed } = context;
  const view = async (target, property, value) => until(() => evaluate(
    `Boolean(${ui(target)} && getComputedStyle(${ui(target)})[${JSON.stringify(property)}] === ${JSON.stringify(value)})`),
  target + ' renders ' + value);
  const swatch = async (index, value) => until(() => evaluate(`(() => {
    const swatch = ${ui(shape(index, 'slide:3'))};
    return swatch && (getComputedStyle(swatch).backgroundColor === ${JSON.stringify(value)}
      || Array.from(swatch.querySelectorAll('svg > path')).some(path =>
        getComputedStyle(path).fill === ${JSON.stringify(value)}));
  })()`), 'the presentation renders the expected swatch on slide ' + index);
  const visible = async (target, expected = true) => until(() => evaluate(`Boolean(${ui(target)}) === ${expected}`), target);
  const select = async index => {
    if (await evaluate(`Boolean(${ui('.slide-picker')})`)) {
      await valueOf('.slide-picker', String(index));
      await until(() => evaluate(`${ui('.slide-picker')}?.value === '${index}'`), 'current slide ' + index);
    } else {
      const row = `.office-nav-item[data-slide-number="${index}"]`;
      await hit('select slide ' + index + ' in the editor', row);
      await until(() => evaluate(`${ui(row)}?.getAttribute('aria-current') === 'page'`), 'editing slide ' + index);
    }
    await visible(page(index));
  };
  const wide = async index => until(() => evaluate(`(() => {
    const canvas = ${ui(page(index))};
    const size = canvas?.getBoundingClientRect();
    return size?.height > 1 && Math.abs(size.width / size.height - 4/3) < .015;
  })()`), 'the actual slide canvas is 4:3');
  const gradient = async index => until(() => evaluate(`(() => {
    const slide = ${ui(page(index))};
    const fill = slide ? getComputedStyle(slide).backgroundImage : '';
    return fill.includes('120deg') && fill.includes('rgb(248, 236, 221)') && fill.includes('rgb(47, 115, 166)');
  })()`), 'the canvas paints the authored thirty degree gradient');
  const stored = path => unzipSync(readFileSync(join(project, path)));
  const background = '.document-ribbon input[aria-label="背景颜色"]';
  const form = '.form-popover form';

  await resize(1536, 968);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await hit('inspect one real slide at a time', '.document-reading-controls button[aria-label="单页查看"]');
  await view(page(1), 'backgroundColor', 'rgb(203, 233, 242)');
  await swatch(1, 'rgb(178, 62, 53)');
  await visible(shape(1, 'inherited:910'));
  await visible(shape(1, 'inherited:911'));
  const offset = index => evaluate(`parseFloat(${ui(shape(index, 'slide:2'))}.style.left)`);
  assert.ok(Math.abs(await offset(1) - 760_000 / 12_191_695 * 100) < .002);
  await shot('checklist-pptx-40-layout-scheme-inherited-shapes');
  await select(2);
  await swatch(2, 'rgb(26, 99, 167)');
  assert.ok(Math.abs(await offset(2) - 1_840_000 / 12_191_695 * 100) < .002);
  await select(3);
  await visible(shape(3, 'inherited:910'), false);
  await visible(shape(3, 'inherited:911'));
  await shot('checklist-pptx-40-master-shape-visibility');
  await select(4);
  await swatch(4, 'rgb(226, 158, 44)');
  await view(page(4), 'backgroundColor', 'rgb(241, 228, 210)');
  await shot('checklist-pptx-40-native-theme-override');
  await select(5);
  await view(page(5), 'backgroundColor', 'rgb(246, 217, 230)');
  await select(6);
  await view(page(6), 'backgroundColor', 'rgb(241, 228, 210)');
  await select(1);
  await hit('activate native slide editing', 'button.document-mode[aria-label="编辑"]');
  await hit('open Design settings', '[role=tab][aria-label="设计"]');
  await hit('choose a different native ratio', 'button[aria-label="宽高比"]');
  await hit('apply standard 4:3 canvas', '[role=menuitem][aria-label="标准 4:3"]');
  await wide(1);
  await hit('open gradient background settings', 'button[aria-label="渐变背景"]');
  await until(() => evaluate(`Boolean(${ui(form)})`), 'gradient background form');
  await evaluate(`(() => {
    const edit = ${ui(form)};
    edit.querySelector('[aria-label="起始颜色"]').value = '#f8ecdd';
    edit.querySelector('[aria-label="结束颜色"]').value = '#2f73a6';
    edit.querySelector('[aria-label="角度（度）"]').value = '30';
    edit.requestSubmit();
  })()`);
  await waitForForm();
  await gradient(1);
  const resizedTitleOffset = await offset(1);
  await shot('checklist-pptx-40-native-gradient-and-standard-canvas');
  await select(2);
  await until(() => evaluate(`${ui(background)}?.value === '#cbe9f2'`), 'solid editor displays slide two’s inherited background');
  await valueOf(background, '#d5e5d5');
  await view(page(2), 'backgroundColor', 'rgb(213, 229, 213)');
  await saveDocument();
  const parts = stored(name);
  const xml = path => Buffer.from(parts[path]).toString();
  assert.match(xml('ppt/presentation.xml'), /<p:sldSz\b[^>]*cx="9144000"[^>]*cy="6858000"/u);
  assert.match(xml('ppt/slides/slide1.xml'), /<a:gradFill\b.*?<a:lin ang="1800000" scaled="1"/su);
  assert.match(xml('ppt/slides/slide2.xml'), /<a:solidFill><a:srgbClr val="D5E5D5"/u);
  assert.match(xml('ppt/slideLayouts/slideLayout11.xml'), /preserve="1"/u);

  await reopenSavedOffice(name, '.slide-surface[data-document-page="1"]');
  await select(1);
  await wide(1);
  await gradient(1);
  await visible(shape(1, 'inherited:910'));
  await visible(shape(1, 'inherited:911'));
  assert.ok(Math.abs(await offset(1) - resizedTitleOffset) < .002);
  await shot('checklist-pptx-40-inherited-design-reopened');
  await select(2);
  await wide(2);
  await view(page(2), 'backgroundColor', 'rgb(213, 229, 213)');
  await select(4);
  await swatch(4, 'rgb(226, 158, 44)');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-40-master-design-desktop-reopened.pptx'));
  }
  passed('PPTX-R024', 'PPTX-R025', 'PPTX-R026', 'PPTX-R027', 'PPTX-R414', 'PPTX-E077', 'PPTX-E082', 'PPTX-E083');
}
