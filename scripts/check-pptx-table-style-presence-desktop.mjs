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
import { replaceSlideTextInput, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const variants = ['colored', 'empty'];
const edited = 'Local cell verified';
const paper = page => `.office-center > .document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const frame = (page, shape = '6') => paper(page) + ` [data-slide-text-object="slide:${shape}"]`;
const table = (page, shape) => frame(page, shape) + ' .office-slide-table';
const cell = (page, shape, row, col) => table(page, shape) + ` tr:nth-of-type(${row + 1}) td:nth-child(${col + 1})`;

export const pptxTableStylePresenceFixtures = variants.map(variant =>
  `regressions/table-styles/pptx-87-style-presence-${variant}-default.pptx`);

export async function checkPptxTableStylePresenceDesktop(context) {
  const { openOffice, reopenSavedOffice, activeDocument, saveDocument, evaluate, until, hit, valueOf, ui, shot,
    resize, host, project, savedChecklistSamples, toggleMax, call } = context;

  const current = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument() })).content.presentation;
  const firstTable = async () => (await current()).slides[0].elements.find(shape => shape.id === '6');
  const target = frame(1) + ' td[data-slide-cell="6:cell:1:1"][tabindex="-1"]';

  async function showPage(page) {
    const single = '.document-reading-controls button[aria-label="单页查看"]';
    const fit = '.document-reading-controls button[aria-label="适应整页"]';
    if (await evaluate(`Boolean(${ui(single)})`)) await hit('use the single-slide table witness view', single);
    if (await evaluate(`Boolean(${ui(fit)})`)) await hit('fit the entire table witness slide', fit);
    const picker = '.document-reading-controls select.slide-picker';
    await until(() => evaluate(`Boolean(${ui(picker)})`), 'the slide picker is mounted');
    await valueOf(picker, String(page));
    await until(() => evaluate(`(() => {
      const table = ${ui(table(page))};
      if (!table) return false;
      const box = table.getBoundingClientRect();
      const viewport = table.closest('.document-body').getBoundingClientRect();
      return box.width > 300 && box.top >= viewport.top && box.bottom <= viewport.bottom;
    })()`), 'the complete table and slide ' + page + ' are on the canvas');
  }

  async function measure(page, ids) {
    const shapes = await evaluate(`(() => {
      return ${JSON.stringify(ids.map(id => frame(page, id)))}.map(selector => {
        const shape = document.querySelector(selector);
        const table = shape.querySelector('table');
        return { borderColors:[...shape.querySelectorAll('[data-slide-table-border]')].map(edge => edge.getAttribute('stroke')),
          rows:[...table.rows].map(row => [...row.cells].map(cell => cell.getBoundingClientRect().toJSON())) };
      });
    })()`);
    const png = await call('Page.captureScreenshot', { format:'png' });
    const bitmap = await loadImage(Buffer.from(png.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const graphics = canvas.getContext('2d');
    graphics.drawImage(bitmap, 0, 0);
    const pixel = (x, y) => Buffer.from(graphics.getImageData(Math.round(x), Math.round(y), 1, 1).data.subarray(0, 3)).toString('hex').toUpperCase();
    return shapes.map(shape => ({
      ...shape,
      sample: (row, col) => {
        const cell = shape.rows[row][col];
        return pixel(cell.x + cell.width * .75, cell.y + cell.height * .72);
      },
      border: (row, col) => {
        const cell = shape.rows[row][col];
        return [-2,-1,0,1,2].map(offset => pixel(cell.x + offset, cell.y + cell.height * .72));
      },
    }));
  }

  async function readAppearance(variant, phase) {
    await showPage(1);
    const [inline] = await measure(1, ['6']);
    const inlinePixels = [inline.sample(0,0), inline.sample(1,0), inline.sample(1,1)];
    assert.deepEqual(inlinePixels, ['F4F5F0','F4F5F0','DB8053']);
    assert.deepEqual(inline.borderColors, ['#722022']);
    assert.ok(inline.border(1,1).includes('722022'));
    await shot(`pptx-87-${variant}-${phase}-empty-inline-style`);

    await showPage(2);
    const [catalog] = await measure(2, ['6']);
    const catalogPixels = [catalog.sample(0,0), catalog.sample(1,0), catalog.sample(2,0)];
    assert.deepEqual(catalogPixels, ['F4F5F0','F4F5F0','F4F5F0']);
    assert.deepEqual(catalog.borderColors, []);
    await shot(`pptx-87-${variant}-${phase}-empty-catalog-style`);

    await showPage(3);
    const [missing, defaults] = await measure(3, ['6','8']);
    const fallbackPixels = [missing.sample(0,0), missing.sample(1,0), missing.sample(2,0), missing.sample(1,1)];
    const defaultPixels = [defaults.sample(0,0), defaults.sample(1,0)];
    assert.deepEqual(fallbackPixels, ['EAF0F7','EAF0F7','F4F5F0','DB8053']);
    assert.ok(missing.borderColors.includes('#CCD8E1'));
    assert.ok(missing.borderColors.includes('#722022'));
    assert.ok(missing.border(1,1).includes('722022'));
    if (variant === 'colored') {
      assert.deepEqual(defaultPixels, ['F2AD62','F6AC99']);
      assert.ok(defaults.borderColors.includes('#174E52'));
    } else {
      assert.deepEqual(defaultPixels, ['F4F5F0','F4F5F0']);
      assert.deepEqual(defaults.borderColors, []);
    }
    await shot(`pptx-87-${variant}-${phase}-unavailable-and-default`);
    return { inlinePixels, catalogPixels, fallbackPixels, defaultPixels,
      authoredInlineBorder:inline.borderColors[0], fallbackBorderColors:[...new Set(missing.borderColors)],
      defaultBorderColors:[...new Set(defaults.borderColors)] };
  }

  await resize(1760, 1030);
  for (const [index, variant] of variants.entries()) {
    const name = basename(pptxTableStylePresenceFixtures[index]);
    const input = join(project, name);
    const originalBytes = readFileSync(input);
    await openOffice(name, paper(1));
    const source = await readAppearance(variant, 'source');
    const inline = await firstTable();
    assert.deepEqual(inline.inlineTableStyle, {});
    const identity = inline.meta.nodeId;
    await showPage(1);
    await hit('switch the table witness to native editing', 'button.document-mode[aria-label="编辑"]');
    const editor = target + slideTextEditor;
    await until(() => evaluate(`(() => {
      const td = ${ui(target)};
      if (!td) return false;
      if (!td.matches(${JSON.stringify(slideTextEditor)})) td.dispatchEvent(new KeyboardEvent('keydown', { key:'F2', bubbles:true }));
      return Boolean(td.matches(${JSON.stringify(slideTextEditor)}));
    })()`), 'open native text editing after the table is mounted');
    await replaceSlideTextInput(context, editor, edited);
    await until(async () => (await firstTable()).rows[1].cells[1].text === edited, 'the same cell changed in the current AST');
    assert.deepEqual(readFileSync(input), originalBytes);
    await saveDocument();
    await reopenSavedOffice(name, paper(1));
    assert.equal((await firstTable()).meta.nodeId, identity);
    assert.equal((await firstTable()).rows[1].cells[1].text, edited);
    await until(() => evaluate(ui(cell(1, '6', 1, 1)) + '?.textContent === ' + JSON.stringify(edited)),
      'the cold-reopened cell displays the native text edit');
    const reopened = await readAppearance(variant, 'reopened');
    assert.deepEqual(reopened, source);

    const before = unzipSync(originalBytes);
    const bytes = readFileSync(input);
    const after = unzipSync(bytes);
    assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
    const changes = Object.keys(before).filter(part => !Buffer.from(before[part]).equals(after[part])).sort();
    assert.deepEqual(changes, ['ppt/slides/slide1.xml']);
    const part = Buffer.from(after['ppt/slides/slide1.xml']).toString();
    assert.match(part, /<a:tableStyle\b[^>]*styleName="Explicit empty inline"\s*\/>/u);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive:true });
      copyFileSync(input, join(savedChecklistSamples, `pptx-87-${variant}-default-desktop-reopened.pptx`));
      writeFileSync(join(savedChecklistSamples, `pptx-87-${variant}-default-pixel-audit.json`),
        JSON.stringify({ source, reopened, identity, changes, edited }, null, 2) + '\n');
    }
    await toggleMax(false);
    console.log('PPTX verified empty inline, empty catalog and missing style with ' + variant + ' default after desktop save and reopen');
  }
}
