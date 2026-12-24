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
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-67-smartart-native-layout-palette-style.pptx';
export const pptxDiagramStyleFixtures = [name];

export async function checkPptxDiagramStyleDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const slide = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const diagram = slide + ' [data-slide-diagram="31"]';
  const card = diagram + ' [data-shape-preset="roundRect"]';
  const action = title => '.document-ribbon:not([hidden]) [aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.presentation.slides[0].elements.find(shape => shape.id === '31').diagram;
  const edit = async () => {
    await hit('enter native SmartArt editing', 'button.document-mode[aria-label="编辑"]');
    await hit('select diagram', slide + ' [data-slide-shape="31"]');
    await hit('show diagram appearance controls', '[role=tab][aria-label="图示设计"]');
  };
  const set = async (title, value) => {
    const selector = ui(action(title));
    await until(() => evaluate('Boolean(' + selector + ')'), 'shown control ' + title);
    await evaluate(`${selector}.value = ${JSON.stringify(value)}; ${selector}.dispatchEvent(new Event('change', { bubbles: true }))`);
  };
  const bounds = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(card)}), item => item.getBoundingClientRect().toJSON())`);
  const yOrder = async () => {
    const range = await bounds();
    return range.length === 3 && Math.abs(range[0].x - range[1].x) < 1 && Math.abs(range[1].x - range[2].x) < 1
      && range[0].bottom < range[1].top && range[1].bottom < range[2].top;
  };
  const shadow = () => evaluate(`getComputedStyle(${ui(card + ' svg')}).filter`);
  const paint = rgb => until(async () => {
    const rect = (await bounds())[0];
    if (!rect || rect.width < 30 || rect.height < 30) return false;
    const frame = await call('Page.captureScreenshot', { format: 'png' });
    const bitmap = await loadImage(Buffer.from(frame.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const pixel = canvas.getContext('2d');
    pixel.drawImage(bitmap, 0, 0);
    const left = Math.ceil(rect.x + rect.width * .15);
    const top = Math.ceil(rect.y + rect.height * .12);
    const width = Math.floor(rect.width * .72);
    const height = Math.floor(rect.height * .77);
    const values = pixel.getImageData(left, top, width, height).data;
    let matched = 0;
    for (let at = 0; at < values.length; at += 24) {
      if (rgb.every((channel, index) => Math.abs(values[at + index] - channel) <= 4)) matched++;
    }
    return matched > 150;
  }, 'rendered process card pixels ' + rgb.join(','));

  await resize(1760, 1100);
  await openOffice(name, slide);
  await hit('show a single process slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit whole process slide', '.document-reading-controls button[aria-label="适应整页"]');
  await shot('checklist-pptx-67-raised-process');
  await paint([178,62,53]);
  const original = await bounds();
  assert.ok(original[0].right < original[1].left && original[1].right < original[2].left);
  await edit();
  await until(async () => (await shadow()).startsWith('drop-shadow('), 'original raised SmartArt card has a visible shadow');
  await set('图示版式', 'vertical');
  await until(async () => (await model()).appearance.layout === 'vertical' && await yOrder(), 'selected process uses an actual vertical layout and direction');
  await set('图示配色', 'accent3');
  await until(async () => (await model()).appearance.palette === 'accent3', 'native SmartArt palette is selected');
  await paint([155,187,89]);
  await shot('checklist-pptx-67-diagram-vertical-accent3');
  await saveDocument();
  const file = join(project, name);
  const initial = unzipSync(readFileSync(file));
  assert.match(Buffer.from(initial['ppt/diagrams/layout1.xml']).toString(), /type="linDir" val="fromT"/u);
  assert.match(Buffer.from(initial['ppt/diagrams/colors1.xml']).toString(), /uniqueId="[^"]+\/accent3_2"/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-67-native-vertical-green-desktop-reopened.pptx'));
  }

  await reopenSavedOffice(name, slide);
  await hit('show a single reopened process slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit the reopened process to a visible reader page', '.document-reading-controls button[aria-label="适应整页"]');
  await until(yOrder, 'vertical SmartArt appears after save and reopen');
  await paint([155,187,89]);
  await shot('checklist-pptx-67-diagram-vertical-accent3-cold');
  await edit();
  await hit('reset selected SmartArt style', action('重置图示样式'));
  await until(async () => {
    const state = await model();
    return state.styleName === 'Simple' && state.appearance.palette === 'accent1' && await shadow() === 'none';
  }, 'native style resets to a simpler outline, palette, and shadow state');
  await shot('pptx-67-style-reset-live-paint');
  await paint([178,62,53]);
  await until(yOrder, 'the reset keeps the chosen vertical layout');
  assert.equal((await model()).drawing.find(shape => shape.text === 'Pressure log').line.width, 2);
  await shot('checklist-pptx-67-diagram-style-reset');
  await saveDocument();
  await reopenSavedOffice(name, slide);
  await hit('show the single reopened style-reset slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit the reopened style-reset paper', '.document-reading-controls button[aria-label="适应整页"]');
  await paint([178,62,53]);
  assert.equal((await model()).styleName, 'Simple');
  await until(yOrder, 'reset native style retains the vertical layout after cold reopen');
  await shot('checklist-pptx-67-diagram-style-reset-cold');
  const reset = unzipSync(readFileSync(file));
  assert.match(Buffer.from(reset['ppt/diagrams/quickStyle1.xml']).toString(), /uniqueId="[^"]+\/quickstyle\/simple1"/u);
  assert.doesNotMatch(Buffer.from(reset['ppt/diagrams/drawing1.xml']).toString(), /<a:outerShdw/u);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'pptx-67-native-style-reset-desktop-reopened.pptx'));
  passed('PPTX-E217', 'PPTX-E218', 'PPTX-E219');
}
