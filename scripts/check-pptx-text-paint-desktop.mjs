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
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-76-native-character-paint.pptx';
export const pptxTextPaintFixtures = [name];
const bitmapPart = 'ppt/media/textureWitness.png';

export async function checkPptxTextPaintDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const shape = number => page(number) + ' [data-slide-text-object="slide:76' + number + '"]';
  const node = number => page(number) + ' [data-slide-shape="76' + number + '"]';
  const glyph = (number, kind) => shape(number) + ' [data-slide-glyph-fill=' + JSON.stringify(kind) + ']';
  const button = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
  const runs = async number => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[number - 1].elements[0].textBody.paragraphs[0].runs;
  const edit = () => hit('enable native text formatting', 'button.document-mode[aria-label="编辑"]');
  const select = async number => {
    await hit('select slide ' + number, '.office-nav [data-slide-number="' + number + '"]');
    await hit('select editable drawing on slide ' + number, node(number));
    await tab('绘图工具');
  };
  const fitReader = async () => {
    const singlePage = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate('Boolean(' + ui(singlePage) + ')')) await hit('show one page for color proof', singlePage);
    await hit('fit full slide', '.document-reading-controls button[aria-label="适应整页"]');
  };
  const go = async number => {
    const control = ui('.document-reading-controls .slide-picker');
    await until(() => evaluate('Boolean(' + control + ')'), 'reader slide navigation is present');
    await evaluate(`${control}.value = ${JSON.stringify(String(number))}; ${control}.dispatchEvent(new Event('change', { bubbles: true }))`);
  };
  const paintCommand = async label => {
    await until(() => evaluate('Boolean(' + ui(button(label)) + ')'), 'ready character paint button');
    if (await evaluate(`${ui(button(label))}.closest('[data-office-group]')?.dataset.officeGroup === 'compact'`)) {
      await hit('open the condensed WordArt controls', '.office-group-trigger[aria-label="艺术字"]');
      await hit(label, '.office-group-popup button[aria-label="' + label + '"]:not(:disabled)');
    } else await hit(label, button(label));
  };
  const form = async (label, values) => {
    await paintCommand(label);
    await until(() => evaluate('Boolean(document.querySelector(".form-popover form"))'), label + ' popover');
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form');
      for (const [field, value] of ${JSON.stringify(Object.entries(values))}) form.querySelector('[aria-label="' + field + '"]').value = value;
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const raster = (selector, colors, tolerance = 4, minimum = 30) => until(async () => {
    const window = await evaluate(`(() => {
      const node = ${ui(selector)};
      if (!node) return;
      const r = node.getBoundingClientRect();
      return [Math.max(0, r.left - 5), Math.max(0, r.top - 5), Math.min(innerWidth, r.right + 5), Math.min(innerHeight, r.bottom + 5)];
    })()`);
    if (!window || window[2] <= window[0] || window[3] <= window[1]) return false;
    const screenshot = await call('Page.captureScreenshot', { format: 'png' });
    const img = await loadImage(Buffer.from(screenshot.data, 'base64'));
    const canvas = createCanvas(img.width, img.height);
    const pixels = canvas.getContext('2d');
    pixels.drawImage(img, 0, 0);
    const values = pixels.getImageData(Math.ceil(window[0]), Math.ceil(window[1]), Math.floor(window[2] - window[0]), Math.floor(window[3] - window[1])).data;
    const counts = colors.map(() => 0);
    for (let at = 0; at < values.length; at += 16) {
      for (const [index, rgb] of colors.entries()) {
        if (rgb.every((channel, offset) => Math.abs(values[at + offset] - channel) <= tolerance)) counts[index]++;
      }
    }
    return counts.every(count => count > minimum);
  }, 'the real slide paints the selected glyph colors ' + colors.join(' | '));
  const bitmap = unzipSync(readFileSync(join(project, name)))[bitmapPart];
  const bitmapPath = join(project, 'terminal-texture-witness.png');
  writeFileSync(bitmapPath, bitmap);

  await resize(1760, 1080);
  await openOffice(name, page(1));
  await fitReader();
  await edit();
  await select(1);
  await evaluate(`${ui(node(1))}.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
  const inline = ui(node(1) + ' ' + slideTextEditor);
  await until(() => evaluate('Boolean(' + inline + ')'), 'the real inline editor is available for selecting one styling range');
  await evaluate(selectSlideText(inline, 0, 10));
  await evaluate(`${inline}.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }))`);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const expectedRange = 'TERMINAL 7';
  await form('文字渐变', { '起始颜色': '#9f1d49', '结束颜色': '#174f9e', '角度（度）': '0' });
  await until(async () => {
    const current = await runs(1);
    return current[0].text === expectedRange && current[0].textPaint.kind === 'gradient'
      && current[1].text === ' / OUTBOUND' && current[1].color === '#293B57';
  }, 'only the selected run has the authored two-stop gradient');
  await raster(glyph(1, 'gradient'), [[159,29,73],[23,79,158]], 19, 15);
  await shot('checklist-pptx-76-range-gradient');

  await select(2);
  await form('文字图案', { '图案': 'cross', '前景颜色': '#286354', '底色': '#f8cb65' });
  await until(async () => (await runs(2))[0].textPaint.preset === 'cross', 'native cross hatch is set');
  await raster(glyph(2, 'pattern'), [[40,99,84],[248,203,101]]);
  await shot('checklist-pptx-76-pattern-glyphs');

  await select(3);
  await paintCommand('文字图片填充');
  const picker = '.path-picker[open]';
  const file = picker + ' .path-picker-row[data-path=' + JSON.stringify(bitmapPath) + ']';
  await until(() => evaluate('Boolean(' + ui(file) + ')'), 'the unified picker lists the real extracted texture');
  await evaluate(`${ui(file)}.click(); ${ui(picker + ' button[aria-label="确认"]')}.click()`);
  await until(async () => (await runs(3))[0].textPaint.kind === 'image', 'native glyph fill has the imported image relationship');
  await raster(glyph(3, 'image'), [[21,112,82],[210,82,46]]);
  await shot('checklist-pptx-76-picture-glyphs');

  await select(4);
  await form('文字轮廓', { '轮廓颜色': '#7d1928', '轮廓粗细（pt）': '3.5' });
  await until(async () => (await runs(4))[0].textOutline.color === '#7D1928', 'native outline is set on the glyph run');
  await raster(shape(4), [[125,25,40],[41,59,87]]);
  await shot('checklist-pptx-76-outlined-glyphs');
  await saveDocument();
  const stored = join(project, name);
  const after = unzipSync(readFileSync(stored));
  assert.match(Buffer.from(after['ppt/slides/slide1.xml']).toString(), /<a:rPr[^>]*><a:gradFill/u);
  assert.match(Buffer.from(after['ppt/slides/slide2.xml']).toString(), /<a:rPr[^>]*><a:pattFill[^>]*prst="cross"/u);
  assert.match(Buffer.from(after['ppt/slides/slide3.xml']).toString(), /<a:rPr[^>]*><a:blipFill/u);
  assert.match(Buffer.from(after['ppt/slides/slide4.xml']).toString(), /<a:rPr[^>]*><a:ln[^>]*w="44450"/u);
  assert.deepEqual(after[(await runs(3))[0].textPaint.partPath], bitmap);
  await reopenSavedOffice(name, '.slide-surface');
  await fitReader();
  await go(1);
  await raster(glyph(1, 'gradient'), [[159,29,73],[23,79,158]], 19, 15);
  await go(2);
  await raster(glyph(2, 'pattern'), [[40,99,84],[248,203,101]]);
  await go(3);
  await raster(glyph(3, 'image'), [[21,112,82],[210,82,46]]);
  await go(4);
  await raster(shape(4), [[125,25,40],[41,59,87]]);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(stored, join(savedChecklistSamples, 'pptx-76-native-character-paint-desktop-reopened.pptx'));
  }
  passed('PPTX-E147','PPTX-E148','PPTX-E149','PPTX-E150');
}
