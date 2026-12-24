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

const name = 'pptx-66-smartart-split-picture-relationships.pptx';
export const pptxDiagramSplitFixtures = [name];
const image = 'ppt/media/diagramIntakeCard.png';

export async function checkPptxDiagramSplitDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const slide = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const button = title => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
  const current = () => slide + ' [data-slide-shape="31"]';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const item = async () => (await deck()).slides[0].elements.find(node => node.id === '31');
  const tab = title => hit('open tab ' + title, '[role=tab][aria-label=' + JSON.stringify(title) + ']');
  const sheet = () => evaluate(`${ui(slide)}?.getBoundingClientRect().toJSON()`);
  const paintedImage = async () => until(async () => {
    const present = await evaluate(`Array.from(${ui(slide)}?.querySelectorAll('.office-slide-geometry image') ?? [])
      .some(node => node.getAttribute('href')?.startsWith('data:image/png;base64,'))`);
    if (!present) return false;
    const rect = await sheet();
    if (!rect) return false;
    const capture = await call('Page.captureScreenshot', { format: 'png' });
    const png = await loadImage(Buffer.from(capture.data, 'base64'));
    const canvas = createCanvas(png.width, png.height);
    const pixels = canvas.getContext('2d');
    pixels.drawImage(png, 0, 0);
    const samples = pixels.getImageData(Math.ceil(rect.x), Math.ceil(rect.y), Math.floor(rect.width) - 2,
      Math.min(Math.floor(rect.height), png.height - Math.ceil(rect.y) - 25)).data;
    const colors = [0, 0];
    for (let index = 0; index < samples.length; index += 32) {
      for (const [slot, [r, g, b]] of [[30,82,104], [43,152,107]].entries()) {
        if (samples[index] === r && samples[index + 1] === g && samples[index + 2] === b) colors[slot]++;
      }
    }
    return colors.every(value => value > 100);
  }, 'native embedded diagram image paints both source colors');

  await resize(1660, 1080);
  await openOffice(name, slide);
  await hit('fit diagram source', '.document-reading-controls button[aria-label="适应整页"]');
  await paintedImage();
  await hit('edit diagram source', 'button.document-mode[aria-label="编辑"]');
  await hit('select native graphic frame', current());
  await tab('图示设计');
  await hit('split SmartArt into ordinary drawing shapes', button('拆为可编辑形状'));
  await until(async () => (await item()).type === 'group', 'native fallback cache converted to a regular DrawingML group');
  await paintedImage();
  await shot('checklist-pptx-66-native-diagram-split-group');
  await saveDocument();
  const file = join(project, name);
  const split = unzipSync(readFileSync(file));
  assert.match(Buffer.from(split['ppt/slides/slide1.xml']).toString(), /<p:grpSp\b[^>]*><p:nvGrpSpPr><p:cNvPr id="31"/u);
  assert.match(Buffer.from(split['ppt/slides/_rels/slide1.xml.rels']).toString(), /Target="..\/media\/diagramIntakeCard.png"/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-66-diagram-split-group-desktop-reopened.pptx'));
  }

  await reopenSavedOffice(name, slide);
  await paintedImage();
  await shot('checklist-pptx-66-native-diagram-group-cold');
  await hit('edit decomposed group after reopening', 'button.document-mode[aria-label="编辑"]');
  await hit('select ordinary drawing group', current());
  await tab('对象格式');
  await hit('ungroup into separately editable shapes', button('取消组合'));
  await until(async () => (await deck()).slides[0].elements.every(node => node.id !== '31'), 'the standard ungroup command now addresses the former SmartArt group');
  await tab('开始');
  await hit('change editable shape text', button('替换文字'));
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form');
    const [from, to] = form.querySelectorAll('input');
    from.value = 'Pressure log'; to.value = 'Pressure log confirmed';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await paintedImage();
  await until(async () => (await deck()).slides[0].elements.some(node => node.text === 'Pressure log confirmed'),
    'ordinary DrawingML editing changes a formerly cached text label');
  await saveDocument();
  await reopenSavedOffice(name, slide);
  await paintedImage();
  const final = (await deck()).slides[0].elements;
  assert.ok(final.some(node => node.text === 'Pressure log confirmed'));
  assert.ok(final.some(node => node.fill?.resourceId === image));
  await shot('checklist-pptx-66-split-shapes-independently-edited');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'pptx-66-diagram-split-edited-desktop-reopened.pptx'));
  passed('PPTX-E221');
}
