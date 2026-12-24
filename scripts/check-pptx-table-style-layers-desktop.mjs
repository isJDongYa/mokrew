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

const fixture = 'regressions/table-styles/pptx-76-rtl-table-style-layers.pptx';
const name = basename(fixture);
const edited = 'ENTRY audited';
const paper = page => `.office-center > .document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const frame = page => paper(page) + ' [data-slide-text-object="slide:6"]';
const cell = (page, row, column) => frame(page) + ` .office-slide-table tr:nth-of-type(${row + 1}) td:nth-child(${column + 1})`;
const edge = (page, key) => frame(page) + ` [data-slide-table-border="${key}"]`;

export const pptxTableStyleLayersFixtures = [fixture];

export async function checkPptxTableStyleLayersDesktop(context) {
  const { openOffice, reopenSavedOffice, activeDocument, saveDocument, evaluate, until, hit, valueOf, ui, shot,
    resize, host, project, savedChecklistSamples, passed, call } = context;
  const input = join(project, name);
  const diskBefore = readFileSync(input);
  const observed = [];
  const state = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const tableModel = (model, page) => page === 3
    ? model.slides[page - 1].elements.find(shape => shape.id === '70').children[0]
    : model.slides[page - 1].elements.find(shape => shape.id === '6');
  const openPage = async page => {
    const picker = 'select.slide-picker';
    if (await evaluate('Boolean(' + ui('.document-reading-controls button[aria-label="单页查看"]') + ')')) {
      await hit('show the complete table witness in the reader', '.document-reading-controls button[aria-label="单页查看"]');
    }
    if (await evaluate('Boolean(' + ui('.document-reading-controls button[aria-label="适应整页"]') + ')')) {
      await hit('fit the slide canvas in the viewport', '.document-reading-controls button[aria-label="适应整页"]');
    }
    await until(() => evaluate('Boolean(' + ui(picker) + ')'), 'the slide picker is available in reader mode');
    await valueOf(picker, String(page));
    await until(() => evaluate(`(() => {
      const table = ${ui(frame(page) + ' .office-slide-table')};
      if (!table) return false;
      const rect = table.getBoundingClientRect();
      const view = table.closest('.document-body').getBoundingClientRect();
      return rect.width > 300 && rect.top >= view.top && rect.bottom <= view.bottom;
    })()`), 'show the complete single-slide table witness ' + page);
  };

  async function framePixels(page) {
    const regions = await evaluate(`(() => {
      const table = ${ui(frame(page) + ' .office-slide-table')};
      const root = ${ui(frame(page))}.getBoundingClientRect();
      return { rightToLeft: table.dir === 'rtl', root: root.toJSON(), cells: Array.from(table.rows, row =>
        Array.from(row.cells, td => ({ rect: td.getBoundingClientRect().toJSON(), background: getComputedStyle(td).backgroundColor }))) };
    })()`);
    const png = await call('Page.captureScreenshot', { format: 'png' });
    const bitmap = await loadImage(Buffer.from(png.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const graphics = canvas.getContext('2d');
    graphics.drawImage(bitmap, 0, 0);
    const pixel = (x, y) => Buffer.from(graphics.getImageData(Math.round(x), Math.round(y), 1, 1).data.subarray(0, 3)).toString('hex').toUpperCase();
    const cellPixel = (row, col, x = .7, y = .72) => {
      const { rect } = regions.cells[row][col];
      return pixel(rect.left + x * rect.width, rect.top + y * rect.height);
    };
    return { ...regions, cellPixel, pixel };
  }

  async function checkRtl(stage) {
    const picture = ui(cell(1, 2, 3));
    await until(() => evaluate(`getComputedStyle(${picture}).backgroundImage.includes('data:image/svg+xml')`),
      'the local cell image resolves using the slide relationship and native crop');
    const view = await framePixels(1);
    assert.equal(view.rightToLeft, true);
    assert.ok(view.cells[0][0].rect.left > view.cells[0][4].rect.right);
    const colors = [
      view.cellPixel(0, 0), view.cellPixel(0, 4), view.cellPixel(4, 0), view.cellPixel(4, 4),
      view.cellPixel(0, 2), view.cellPixel(4, 2), view.cellPixel(1, 0), view.cellPixel(1, 4),
      view.cellPixel(1, 1), view.cellPixel(1, 2), view.cellPixel(2, 2),
      view.cellPixel(2, 3, .35), view.cellPixel(2, 3, .95),
    ];
    assert.deepEqual(colors, ['4A79AF','C84055','437A52','B55C9D','F2AD62','DB9BAF','88BAB2','E7BF7B',
      '76C1A7','A9ABF5','132E46','8D46C8','132E46']);
    assert.equal(view.cells[2][2].background, 'rgba(0, 0, 0, 0)');
    const patternPixels = new Set();
    for (let x = .15; x < .85; x += .015) {
      for (let y = .56; y < .89; y += .025) patternPixels.add(view.cellPixel(1, 3, x, y));
    }
    assert.ok(patternPixels.has('CDEDFF') && [...patternPixels].some(rgb => {
      const [r,g,b] = rgb.match(/../gu).map(value => Number.parseInt(value,16));
      return r < 45 && g < 118 && b > 100 && b < 175;
    }), 'the diagonal cross pattern has visible marks and its background');
    const outside = await evaluate(`(() => {
      const line = ${ui(edge(1, 'v:1:0'))};
      const diagonal = ${ui(edge(1, 'diag-down:4:1'))};
      const inside = ${ui(edge(1, 'v:1:1'))};
      const bounds = line.ownerSVGElement.getBoundingClientRect();
      const viewBox = line.ownerSVGElement.viewBox.baseVal;
      const x = (line.x1.baseVal.value - viewBox.x) / viewBox.width;
      return { right: bounds.left + x * bounds.width, x, viewport: bounds.toJSON(), outside: line.getAttribute('stroke'),
        strokeWidth: parseFloat(getComputedStyle(line).strokeWidth), inside: inside.getAttribute('stroke'),
        diagonalOrientation: Number(diagonal.getAttribute('x1')) < Number(diagonal.getAttribute('x2')),
        diagonalCap: diagonal.getAttribute('stroke-linecap') };
    })()`);
    assert.ok(Math.abs(outside.right - view.root.right) < 1, 'RTL edge aligns to the table: ' + JSON.stringify({ outside, table: view.root }));
    assert.equal(outside.outside, '#174E52');
    assert.equal(outside.inside, '#42465C');
    assert.ok(outside.strokeWidth > 2);
    assert.equal(outside.diagonalOrientation, true);
    assert.equal(outside.diagonalCap, 'round');
    const borderY = view.cells[1][0].rect.top + view.cells[1][0].rect.height * .7;
    const linePixels = [-2,-1,0,1,2].map(offset => view.pixel(view.root.right + offset, borderY));
    assert.ok(linePixels.includes('174E52'), 'the rendered right edge contains the reference color: ' + JSON.stringify(linePixels));
    const fonts = await evaluate(`(() => {
      const styles = ${JSON.stringify([cell(1,0,2),cell(1,0,4)])}.map(selector =>
        getComputedStyle(document.querySelector(selector + ' .slide-table-paragraph > span')));
      return styles.map(style => ({ weight: style.fontWeight, family: style.fontFamily }));
    })()`);
    assert.equal(fonts[0].weight, '700');
    assert.equal(fonts[1].weight, '400');
    const model = tableModel(await state(), 1);
    assert.equal(model.tableFill.color, '#132E46');
    assert.equal(model.rows[2].cells[2].fill.kind, 'none');
    assert.equal(model.rows[2].cells[3].fill.partPath, 'ppt/media/table-route-color.png');
    assert.equal(model.rows[1].cells[3].fill.preset, 'diagCross');
    observed.push({ stage, page: 1, colors, stroke: outside.outside, innerStroke: outside.inside, fonts });
  }

  async function checkLtrAndGroup(stage) {
    await openPage(2);
    const plain = await framePixels(2);
    assert.equal(plain.rightToLeft, false);
    assert.ok(plain.cells[0][0].rect.right < plain.cells[0][4].rect.left);
    const colors = [plain.cellPixel(0,0), plain.cellPixel(0,4), plain.cellPixel(4,0), plain.cellPixel(4,4),
      plain.cellPixel(1,1), plain.cellPixel(2,1), plain.cellPixel(2,2)];
    assert.deepEqual(colors, ['C84055','4A79AF','B55C9D','437A52','F6AC99','FFE7BC','F2D591']);
    assert.equal(plain.cells[2][2].background, 'rgba(0, 0, 0, 0)');
    await shot(`pptx-76-${stage}-horizontal-style-bands`);
    await openPage(3);
    const group = await framePixels(3);
    assert.deepEqual([group.cellPixel(0, 0), group.cellPixel(2, 2)], ['D3B35B','75A5A8']);
    assert.equal(tableModel(await state(), 3).tableFill.kind, 'group');
    await shot(`pptx-76-${stage}-inline-and-group-fill`);
    observed.push({ stage, page: 2, colors }, { stage, page: 3, inlineHeader: group.cellPixel(0,0), groupFill: group.cellPixel(2,2) });
  }

  await resize(1760, 1030);
  await openOffice(name, paper(1));
  await openPage(1);
  await checkRtl('source');
  await shot('pptx-76-source-rtl-table-layering');
  await checkLtrAndGroup('source');
  await openPage(1);
  await hit('open native presentation editing for the table witness', 'button.document-mode[aria-label="编辑"]');
  const target = frame(1) + ' td[data-slide-cell="6:cell:1:1"][tabindex="-1"]';
  const editor = target + slideTextEditor;
  await until(() => evaluate(`(() => {
    const td = ${ui(target)};
    if (!td) return false;
    if (!td.matches(${JSON.stringify(slideTextEditor)})) td.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
    return Boolean(td.matches(${JSON.stringify(slideTextEditor)}));
  })()`), 'open the current AST cell after the edit surface is mounted');
  await replaceSlideTextInput(context, editor, edited);
  await until(async () => tableModel(await state(), 1).rows[1].cells[1].text === edited, 'the current AST contains the cell text change');
  assert.deepEqual(readFileSync(input), diskBefore);
  await saveDocument();
  await reopenSavedOffice(name, paper(1));
  assert.equal(tableModel(await state(), 1).rows[1].cells[1].text, edited);
  await openPage(1);
  await checkRtl('reopened');
  await shot('pptx-76-reopened-rtl-table-layering');
  await checkLtrAndGroup('reopened');

  const before = unzipSync(diskBefore);
  const after = unzipSync(readFileSync(input));
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  const changes = Object.keys(before).filter(part => !Buffer.from(before[part]).equals(after[part])).sort();
  assert.deepEqual(changes, ['ppt/slides/slide1.xml']);
  const markup = Buffer.from(after[changes[0]]).toString();
  assert.match(markup, /<a:tblPr\b[^>]*\brtl="1"/u);
  assert.match(markup, /<a:blip r:embed="rId1907"\s*\/>/u);
  assert.match(markup, /<a:pattFill prst="diagCross"/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(input, join(savedChecklistSamples, 'pptx-76-table-styles-native-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-76-table-style-pixel-audit.json'), JSON.stringify({ changes, observed }, null, 2) + '\n');
  }
  passed('PPTX-P180', 'PPTX-P181');
}
