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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const fixture = 'regressions/pptx-93-picture-colour-effects.pptx';
const name = basename(fixture);
const sourceTitle = 'Authored color effect witnesses';
const editedTitle = 'Reviewed authored color effect witnesses';
const slide = '.office-center > .document-body .slide-surface[data-document-page="2"]:not([hidden])';
const sourcePart = 'ppt/slides/slide2.xml';
const coordinates = [[10,10],[30,10],[50,10],[70,10],[30,30]];
const sourcePixel = [64,128,192,255];
const themeBackground = [242,245,239,255];
const expectedFirstPixels = [
  sourcePixel, [196,124,160,255], [160,64,192,255], [64,160,192,255],
  [83,115,198,255], [58,90,154,255], [140,153,211,255], [64,115,172,255],
  [134,128,192,255], sourcePixel, [12,23,35,255], undefined,
  [120,95,153,179], [58,90,154,102], [196,124,142,255], [196,178,124,255],
];

export const pptxPictureColourEffectsFixtures = [fixture];

function assertPixel(actual, expected, label, tolerance = 2) {
  assert.ok(actual?.length === expected.length && expected.every((sample, i) => Math.abs(sample - actual[i]) <= tolerance),
    label + ' expected ' + expected + ' observed ' + actual);
}

export async function checkPptxPictureColourEffectsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf, waitForForm } = context;
  const file = join(project, name);
  const original = readFileSync(file);
  const shape = i => slide + ' [data-slide-text-object="slide:' + (101 + i * 2) + '"]';
  const picture = i => shape(i) + ' .slide-picture-frame > img';
  const images = Array.from({ length: 16 }, (_, index) => picture(index));
  const metadata = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;

  async function chooseSlide() {
    const single = '.document-reading-controls button[aria-label="单页查看"]';
    const fit = '.document-reading-controls button[aria-label="适应整页"]';
    const picker = '.document-reading-controls select.slide-picker';
    if (await evaluate(`Boolean(${ui(single)})`)) await hit('show one color witness slide', single);
    if (await evaluate(`Boolean(${ui(fit)})`)) await hit('fit one whole color witness slide', fit);
    await until(() => evaluate(`Boolean(${ui(picker)})`), 'show the native presentation page picker');
    await valueOf(picker, '2');
    await until(() => evaluate(`(() => {
      const canvas = ${ui(slide)}?.closest('.document-body')?.getBoundingClientRect();
      const card = ${ui(shape(15))}?.getBoundingClientRect();
      return Boolean(canvas && card && card.width > 130 && card.bottom <= canvas.bottom);
    })()`), 'display all sixteen picture swatches inside the slide viewport');
  }

  async function changeTheme(theme) {
    if (await evaluate('document.documentElement.dataset.theme') === theme) return;
    await hit('open Management Center appearance settings', '#activity [data-rail-view="account"]');
    const entry = '.management-home button[aria-label="设置"]';
    if (await evaluate(`Boolean(${ui(entry)})`)) await hit('open application settings', entry);
    const general = '.settings-tabs button[aria-label="常规"]';
    await hit('open general preferences', general);
    const options = '.theme-options button';
    await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(options)}).length === 2`), 'both themes are selectable');
    await hit('select the document witness application theme', options + ':nth-child(' + (theme === 'dark' ? 1 : 2) + ')');
    await hit('apply the application theme using the settings Save button', '.management-footer .primary-button:not([disabled])');
    await until(async () => (await evaluate('document.documentElement.dataset.theme')) === theme, 'verify the active theme on the application shell');
    await hit('return from Management Center to the actual presentation', '.management-header button[aria-label="关闭管理中心"]');
    await chooseSlide();
  }

  async function verifyRendering(phase) {
    const visible = await until(() => evaluate(`(() => {
      const pics = ${JSON.stringify(images)}.map(selector => document.querySelector(selector));
      if (pics.some(image => !image?.complete || image.naturalWidth !== 80)) return null;
      const canvas = document.createElement('canvas');
      canvas.width = 80;
      canvas.height = 40;
      const g = canvas.getContext('2d');
      const colors = pics.map(image => {
        g.clearRect(0,0,80,40);
        g.drawImage(image,0,0);
        return ${JSON.stringify(coordinates)}.map(([x,y]) => Array.from(g.getImageData(x,y,1,1).data));
      });
      g.clearRect(0,0,80,40);
      g.drawImage(pics[11],0,0);
      const pattern = [6,8].map(x => Array.from(g.getImageData(x,6,1,1).data));
      const bounds = pics.map(image => image.parentElement.getBoundingClientRect().toJSON());
      return { colors, pattern, bounds, board: ${ui(slide)}.getBoundingClientRect().toJSON(), theme: document.documentElement.dataset.theme };
    })()`), 'wait for all authored color effect bitmaps on the actual slide');

    for (const [i, expected] of expectedFirstPixels.entries()) {
      if (expected) assertPixel(visible.colors[i][0], expected, phase + ' first swatch of variant ' + i, i === 10 ? 4 : 2);
    }
    const { colors } = visible;
    assert.deepEqual(colors[9], colors[0], 'noFill leaves color and alpha unchanged');
    assertPixel(colors[0][1], [64,128,192,128], 'semi-transparent source pixel');
    assertPixel(colors[0][2], [0,0,0,0], 'empty source pixel');
    assertPixel(colors[1][4], [120,120,120,255], 'HSL lightness on neutral source');
    assertPixel(colors[2][4], [96,96,96,255], 'tint on neutral source');
    for (const i of [1,2,3,14,15]) {
      assert.equal(colors[i][1][3], 128);
      assert.equal(colors[i][2][3], 0);
    }
    assertPixel(colors[5][1], [106,94,153,192], 'multiply over partial source alpha');
    assertPixel(colors[5][2], [204,102,153,128], 'fill over transparent source');
    assert.ok(colors[10][4][0] < colors[10][3][0]);
    assertPixel(visible.pattern[0], [255,255,255,255], 'lighten overlay pattern foreground');
    assertPixel(visible.pattern[1], sourcePixel, 'lighten overlay pattern background');

    const captured = await call('Page.captureScreenshot', { format: 'png' });
    const bitmap = await loadImage(Buffer.from(captured.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const graphics = canvas.getContext('2d');
    graphics.drawImage(bitmap, 0, 0);
    const sample = (rect,x,y) => Array.from(graphics.getImageData(Math.round(rect.x + rect.width * x),
      Math.round(rect.y + rect.height * y), 1, 1).data);
    const screen = [
      sample(visible.board,.94,.065), ...visible.bounds.map(rect => sample(rect,.125,.25)),
      sample(visible.bounds[0],.625,.25), sample(visible.bounds[5],.625,.25),
    ];
    assertPixel(screen[0], themeBackground, 'authored slide paint', 0);
    for (const i of [0,1,2,3,4,5,6,7,8,9,14,15]) assertPixel(screen[1+i], colors[i][0], 'visible figure ' + i, 2);
    assertPixel(screen.at(-2), themeBackground, 'original visible transparency');
    assertPixel(screen.at(-1), [223,173,196,255], 'visible overlay over original transparency');
    await shot('pptx-93-picture-colour-effects-' + phase);
    return { theme: visible.theme, colors, pattern: visible.pattern, screen };
  }

  await resize(1760, 1030);
  await openOffice(name, '.office-center > .document-body .slide-surface');
  await chooseSlide();
  await changeTheme('light');
  const light = await verifyRendering('source-light');
  await changeTheme('dark');
  const dark = await verifyRendering('source-dark');
  assert.equal(light.theme, 'light');
  assert.equal(dark.theme, 'dark');
  assert.deepEqual(light.colors, dark.colors, 'application theme leaves decoded document colors unchanged');
  assert.deepEqual(light.pattern, dark.pattern, 'application theme leaves the painted pattern unchanged');
  assert.deepEqual(light.screen, dark.screen, 'application theme leaves composited slide pixels unchanged');

  const source = (await metadata()).slides[1];
  const projected = source.elements.filter(element => element.type === 'image').map(element => element.pictureEffects);
  assert.deepEqual(projected[1], [{ kind: 'hsl', hue: 120, saturation: -25, luminance: 25 }]);
  assert.deepEqual(projected[3], [{ kind: 'tint', hue: 0, amount: -50 }]);
  assert.deepEqual(projected[5], [{ kind: 'fillOverlay', blend: 'mult', fill: { kind: 'solid', color: '#CC6699', transparency: 50 } }]);
  assert.deepEqual(projected[12].map(effect => effect.kind), ['alphaModFix', 'fillOverlay']);
  assert.deepEqual(projected[13].map(effect => effect.kind), ['fillOverlay', 'alphaModFix']);

  await hit('enter native presentation editing', 'button.document-mode[aria-label="编辑"]');
  await hit('select the color witness slide to edit the title only', '.office-nav [data-slide-number="2"]');
  const ribbon = '.document-ribbon:not([hidden])';
  await hit('open the Home ribbon', ribbon + ' [role=tab][aria-label="开始"]');
  await hit('open the native replace dialog for the title edit', ribbon + ' button[aria-label="替换文字"]');
  await until(() => evaluate('Boolean(document.querySelector(".form-popover form"))'), 'show the title replacement form');
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form');
    const [before, after] = form.querySelectorAll('input');
    before.value = ${JSON.stringify(sourceTitle)};
    after.value = ${JSON.stringify(editedTitle)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await until(async () => (await metadata()).slides[1].elements.find(shape => shape.id === '13').text === editedTitle,
    'see the updated native title before save');
  assert.deepEqual(readFileSync(file), original);
  await saveDocument();
  await reopenSavedOffice(name, '.office-center > .document-body .slide-surface');
  const saved = (await metadata()).slides[1];
  assert.equal(saved.elements.find(shape => shape.id === '13').text, editedTitle);
  assert.deepEqual(saved.elements.filter(element => element.type === 'image').map(element => element.pictureEffects), projected);
  await chooseSlide();
  const reopened = await verifyRendering('cold-dark');
  assert.deepEqual(reopened, dark);

  const initialPackage = unzipSync(original), savedPackage = unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(initialPackage).sort(), Object.keys(savedPackage).sort());
  const changed = Object.keys(initialPackage).filter(part => !Buffer.from(initialPackage[part]).equals(savedPackage[part]));
  assert.deepEqual(changed, [sourcePart]);
  const payloads = part => [...Buffer.from(part).toString().matchAll(/<p:blipFill>(.*?)<\/p:blipFill>/gsu)]
    .map(match => match[1].replace(/\s+\/>/gu, '/>').replace(/<a:blip([^>]*)><\/a:blip>/gu, '<a:blip$1/>'));
  assert.equal(payloads(initialPackage[sourcePart]).length, 16);
  assert.deepEqual(payloads(savedPackage[sourcePart]), payloads(initialPackage[sourcePart]));
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-93-picture-colour-effects-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-93-picture-colour-effects-proof.json'),
      JSON.stringify({ light, dark, reopened, changed, projected }, null, 2) + '\n');
  }
  passed('PPTX-V122');
  console.log('PPTX-P176 supplemental: DrawingML HSL, signed tint, fill blending and alpha verify in source and cold-reopened picture pixels');
}
