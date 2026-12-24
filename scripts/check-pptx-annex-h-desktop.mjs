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

const name = 'pptx-82-annex-h-preset-geometry-grid.pptx';
export const pptxAnnexHFixtures = [name];

export async function checkPptxAnnexHDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize,
    shot, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const pageObject = (number, id) => page(number) + ' [data-slide-text-object="slide:' + id + '"]';
  const mainId = '1145';
  const arrow = pageObject(8, mainId) + ' > .office-slide-geometry > path';
  const fitReader = async () => {
    const selector = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate('Boolean(' + ui(selector) + ')')) await hit('render a single geometry witness page', selector);
    await hit('fit the preset grid inside the canvas', '.document-reading-controls button[aria-label="适应整页"]');
  };
  const go = async number => {
    const picker = ui('.document-reading-controls .slide-picker');
    await until(() => evaluate('Boolean(' + picker + ')'), 'the reader page control is present');
    await evaluate(`${picker}.value = ${JSON.stringify(String(number))}; ${picker}.dispatchEvent(new Event('change', { bubbles: true }))`);
  };
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides;
  const shape = async () => (await model())[7].elements.find(item => item.id === mainId);
  const pathData = () => evaluate(`${ui(arrow)}?.getAttribute('d')`);

  await resize(1760, 1080);
  await openOffice(name, page(1));
  await fitReader();
  const initial = await model();
  assert.equal(initial.length, 10);
  const covered = new Set();
  for (const [index, model] of initial.entries()) {
    const number = index + 1;
    const local = model.elements.filter(shape => Number(shape.id) < 1500);
    await go(number);
    const rects = await until(() => evaluate(`(() => {
      const page = ${ui(page(number))};
      if (!page) return;
      const shapes = ${JSON.stringify(local.map(item => item.id))}.map(id => page.querySelector('[data-slide-text-object="slide:' + id + '"]'));
      if (shapes.some(item => !item || item.getBoundingClientRect().width < 30 || !item.querySelector('.office-slide-geometry path[d]'))) return;
      return shapes.map(item => item.getBoundingClientRect().toJSON());
    })()`), 'all Annex H preset paths are mounted on page ' + number);
    const png = await call('Page.captureScreenshot', { format: 'png' });
    const bitmap = await loadImage(Buffer.from(png.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const graphics = canvas.getContext('2d');
    graphics.drawImage(bitmap, 0, 0);
    for (const [item, { left, top, right, bottom }] of rects.entries()) {
      const x = Math.max(0, Math.floor(left) - 3), y = Math.max(0, Math.floor(top) - 3);
      const width = Math.min(bitmap.width, Math.ceil(right) + 3) - x;
      const height = Math.min(bitmap.height, Math.ceil(bottom) + 3) - y;
      assert.ok(width > 30 && height > 30, 'visible geometry ' + local[item].name);
      const pixels = graphics.getImageData(x, y, width, height).data;
      let witnesses = 0;
      for (let at = 0; at < pixels.length; at += 8) {
        const r = pixels[at], g = pixels[at + 1], b = pixels[at + 2];
        if (r < 170 && g > r + 19 && b > g + 12) witnesses++;
      }
      assert.ok(witnesses > 10, `${local[item].name} generates ${witnesses} visible pixels in its cell`);
      covered.add(local[item].geometry.preset);
    }
    if (number === 1 || number === 8 || number === 10) await shot('checklist-pptx-82-annex-h-grid-' + number);
  }
  assert.equal(covered.size, 186);

  await go(8);
  const original = await until(pathData, 'the unedited right arrow path is present');
  await hit('enter native preset edit mode', 'button.document-mode[aria-label="编辑"]');
  await hit('select native arrow slide', '.office-nav [data-slide-number="8"]');
  const picked = page(8) + ' [data-slide-shape="1145"]';
  await hit('activate the standard right arrow', picked);
  const adjust = ui(picked + ' [data-adjustment-handle="0"]');
  await until(() => evaluate('Boolean(' + adjust + ')'), 'the native Annex H arrow handle is available');
  await evaluate(`${adjust}.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowUp', shiftKey: true, bubbles: true }))`);
  await until(async () => (await shape()).geometry.adjustments.some(guide => guide.name === 'adj1')
    && await pathData() !== original, 'native adjusted arrow draws a new outline');
  const expected = await pathData();
  await shot('checklist-pptx-82-native-preset-handle');
  await saveDocument();
  const saved = join(project, name);
  const bytes = unzipSync(readFileSync(saved));
  assert.match(Buffer.from(bytes['ppt/slides/slide8.xml']).toString(), /<a:gd[^>]*name="adj1"[^>]*fmla="val \d+"/u);
  await reopenSavedOffice(name, '.slide-surface');
  await fitReader();
  await go(8);
  await until(async () => await pathData() === expected, 'reopened right arrow draws the exact native adjusted outline');
  assert.equal((await model()).flatMap(slide => slide.elements).filter(row => Number(row.id) < 1500).length, 186);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(saved, join(savedChecklistSamples, 'pptx-82-annex-h-native-desktop-reopened.pptx'));
  }
  passed('PPTX-V007');
}
