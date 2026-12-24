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

const name = 'pptx-74-native-text-warp-and-wordart.pptx';
export const pptxWordArtFixtures = [name];

export async function checkPptxWordArtDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const art = (number, preset) => page(number) + ' [data-slide-word-art="' + preset + '"]';
  const button = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
  const edit = () => hit('enter edit mode', 'button.document-mode[aria-label="编辑"]');
  const select = number => hit('select slide ' + number, '.office-nav [data-slide-number="' + number + '"]');
  const model = async number => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[number - 1].elements[0];
  const fitReader = async () => {
    const singlePage = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate('Boolean(' + ui(singlePage) + ')')) await hit('show one presentation page', singlePage);
    await hit('fit the entire slide canvas', '.document-reading-controls button[aria-label="适应整页"]');
  };
  const go = async number => {
    const control = ui('.document-reading-controls .slide-picker');
    await until(() => evaluate('Boolean(' + control + ')'), 'the reader slide navigation input is present');
    await evaluate(`${control}.value = ${JSON.stringify(String(number))}; ${control}.dispatchEvent(new Event('change', { bubbles: true }))`);
  };
  const form = async (label, values) => {
    const control=button(label);
    await until(() => evaluate('Boolean(' + ui(control) + ')'), label + ' available');
    const group=await evaluate(ui(control) + '.closest(\'[data-office-group="compact"]\')?.querySelector(".office-group-trigger")?.getAttribute("aria-label")');
    if (group) {
      await hit('expand ' + group, '.office-group-trigger[aria-label=' + JSON.stringify(group) + ']');
      await hit(label, control.replace('.document-ribbon:not([hidden])','.office-group-popup'));
    } else await hit(label, control);
    await until(() => evaluate('Boolean(document.querySelector(".form-popover form"))'), label + ' popover');
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form');
      for (const [field, value] of ${JSON.stringify(Object.entries(values))}) form.querySelector('[aria-label="' + field + '"]').value = value;
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const raster = (selector, rgb, minimum = 70) => until(async () => {
    const window = await evaluate(`(() => {
      const node = ${ui(selector)};
      if (!node) return;
      const r = node.getBoundingClientRect();
      return [Math.max(0, r.left - 10), Math.max(0, r.top - 30), Math.min(innerWidth, r.right + 10), Math.min(innerHeight, r.bottom + 30)];
    })()`);
    if (!window || window[2] <= window[0] || window[3] <= window[1]) return false;
    const img = await call('Page.captureScreenshot', { format: 'png' });
    const bitmap = await loadImage(Buffer.from(img.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const context = canvas.getContext('2d');
    context.drawImage(bitmap, 0, 0);
    const rgba = context.getImageData(Math.ceil(window[0]), Math.ceil(window[1]), Math.floor(window[2] - window[0]), Math.floor(window[3] - window[1])).data;
    let samples = 0;
    for (let at = 0; at < rgba.length; at += 12) {
      if (rgb.every((component, channel) => Math.abs(component - rgba[at + channel]) <= 4)) samples++;
    }
    return samples > minimum;
  }, 'the actual presentation text renders RGB ' + rgb.join(','));
  const baseline = (selector, phrase) => until(() => evaluate(`(() => {
    const wordart = ${ui(selector)};
    const glyphs = wordart?.querySelector('g text');
    if (!glyphs || glyphs.textContent !== ${JSON.stringify(phrase)}) return false;
    const n = glyphs.getNumberOfChars();
    return glyphs.querySelector('textPath') && n > 4 &&
      Math.abs(glyphs.getRotationOfChar(0) - glyphs.getRotationOfChar(n - 1)) > 12;
  })()`), 'actual glyphs run along native DrawingML arc ' + phrase);
  const envelope = selector => until(() => evaluate(`(() => {
    const wordart = ${ui(selector)};
    const uses = wordart?.querySelectorAll('g use');
    return uses?.length > 30 && new Set(Array.from(uses, node => node.getAttribute('transform'))).size > 30;
  })()`), 'glyphs are actually mapped between the native envelope paths');

  await resize(1740, 1060);
  await openOffice(name, page(1));
  await fitReader();
  await baseline(art(1, 'textArchUp'), 'North Intake');
  await raster(art(1, 'textArchUp'), [148, 39, 112]);
  assert.deepEqual((await model(1)).textBody.properties.textWarp.adjustments, [{ name: 'adj', formula: 'val 9300000' }]);
  await shot('checklist-pptx-74-native-adjusted-arch');
  await go(2);
  await envelope(art(2, 'textWave1'));
  await raster(art(2, 'textWave1'), [0,85,142]);
  await shot('checklist-pptx-74-native-adjusted-wave');

  await edit();
  await select(3);
  const plain = page(3) + ' [data-slide-shape="743"]';
  await hit('select ordinary shape text to set solid fill', plain);
  await tab('开始');
  const color = '.document-ribbon input[aria-label="文字颜色"]:not(:disabled)';
  await until(() => evaluate('Boolean(' + ui(color) + ')'), 'Font color toolbar control is active');
  await evaluate(`${ui(color)}.value = '#005f32'; ${ui(color)}.dispatchEvent(new Event('change', { bubbles: true }))`);
  await until(async () => (await model(3)).textBody.paragraphs[0].runs[0].color === '#005F32', 'native run receives solid ink');
  await raster(plain, [0,95,50]);
  await tab('绘图工具');
  await form('艺术字变形', { '形态': 'textInflate' });
  await envelope(art(3, 'textInflate'));
  await raster(art(3, 'textInflate'), [0,95,50]);

  await select(4);
  await tab('插入');
  await form('插入艺术字', { '艺术字正文': 'Measure the flow', '形态': 'textArchDown', '文字颜色': '#ac2824' });
  await baseline(art(4, 'textArchDown'), 'Measure the flow');
  const inserted = (await model(4)).id;
  const selected = page(4) + ' [data-slide-shape=' + JSON.stringify(inserted) + ']';
  await evaluate(`${ui(selected)}.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
  const editor = ui(selected + ' textarea.document-inline-input:not([readonly])');
  await until(() => evaluate('Boolean(' + editor + ')'), 'inserted WordArt supports text editing');
  await evaluate(editor + '.select()');
  await call('Input.insertText', {text:'Measure outlet flow'});
  for (const type of ['keyDown','keyUp'])
    await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await baseline(art(4, 'textArchDown'), 'Measure outlet flow');
  await raster(art(4, 'textArchDown'), [172,40,36]);
  await shot('checklist-pptx-74-inserted-editable-wordart');
  await saveDocument();
  const file = join(project, name);
  const saved = unzipSync(readFileSync(file));
  const xml3 = Buffer.from(saved['ppt/slides/slide3.xml']).toString();
  const xml4 = Buffer.from(saved['ppt/slides/slide4.xml']).toString();
  assert.match(xml3, /<a:srgbClr val="005F32"/iu);
  assert.match(xml3, /<a:prstTxWarp[^>]*prst="textInflate"/u);
  assert.match(xml4, /<a:bodyPr[^>]*fromWordArt="1"/u);
  assert.match(xml4, /<a:prstTxWarp[^>]*prst="textArchDown"/u);
  await reopenSavedOffice(name, '.slide-surface');
  await fitReader();
  await go(3);
  await envelope(art(3, 'textInflate'));
  await raster(art(3, 'textInflate'), [0,95,50]);
  await go(4);
  await baseline(art(4, 'textArchDown'), 'Measure outlet flow');
  await raster(art(4, 'textArchDown'), [172,40,36]);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-74-native-wordart-desktop-reopened.pptx'));
  }
  passed('PPTX-P168', 'PPTX-E126', 'PPTX-E146', 'PPTX-E156');
}
