import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { assertSavedPivotRendering, pivotRenderingFixture } from './check-xlsx-pivot-rendering.mjs';

export const pivotRenderingFixtures = [pivotRenderingFixture];

export async function checkXlsxPivotRendering({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit,
  resize, toggleMax, valueOf, waitForForm, gridValue, project, savedChecklistSamples, passed }) {
  const grid = '.worksheet-grid';
  const chart = '.worksheet-drawing canvas[aria-label="Shipment totals by department"]';
  const slicer = '.worksheet-slicer [role=listbox][aria-label="Department selector"]';
  const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
  const native = join(project, pivotRenderingFixture);
  const selectedLabel = selector => evaluate(ui(selector) + '?.textContent');
  async function position(expected, dx) {
    await until(() => evaluate(`(() => {
      const plotted = ${ui(chart)}?.getBoundingClientRect(), anchor = ${ui(cell(expected))}?.getBoundingClientRect();
      return plotted && anchor && Math.abs(plotted.left - anchor.left - ${dx}) < 2 && Math.abs(plotted.top - anchor.top) < 2;
    })()`), 'the native chart anchor tracks ' + expected);
  }
  async function verify(suffix) {
    await gridValue('Outline report', 'D5', '300');
    await gridValue('Outline report', 'D6', '450');
    await gridValue('Outline report', 'D8', '750');
    await until(() => evaluate(ui(cell('D5')) + '?.dataset.pivotRowTotal === "subtotal" && '
      + ui(cell('D6')) + '?.dataset.pivotRowTotal === "subtotal" && ' + ui(cell('D8')) + '?.dataset.pivotRowTotal === "grand"'),
    'paint the real subtotal and grand-total cells');
    const css = await evaluate('getComputedStyle(' + ui(cell('D8')) + ').borderBlockStartColor');
    assert.equal(css, 'rgb(70, 177, 225)');
    assert.equal(await selectedLabel(cell('C5')), '');
    await gridValue('Outline report', 'C7', 'February');
    assert.equal(await evaluate(ui(cell('B5') + ' .worksheet-pivot-group') + '?.getAttribute("aria-label")'), '组已折叠');
    assert.equal(await evaluate(ui(cell('B6') + ' .worksheet-pivot-group') + '?.getAttribute("aria-label")'), '组已展开');
    assert.equal(await evaluate('getComputedStyle(' + ui(cell('B5') + ' .worksheet-pivot-group') + ', "::before").content'), '"+"');
    const items = await evaluate('Array.from(' + ui(slicer) + '.querySelectorAll("[role=option]"), node => '
      + '[node.textContent, node.getAttribute("aria-selected"), getComputedStyle(node).backgroundColor])');
    assert.deepEqual(items, [['North', 'false', 'rgb(255, 255, 255)'], ['East', 'true', 'rgb(215, 232, 250)']]);
    const geometry = await evaluate(`(() => {
      const box = ${ui('.worksheet-slicer')}.getBoundingClientRect(), anchor = ${ui(cell('B10'))}?.getBoundingClientRect();
      return { width: box.width, x: anchor && box.left - anchor.left, y: anchor && box.top - anchor.top };
    })()`);
    assert.ok(geometry.width >= 180 && Math.abs(geometry.x - 8) < 2 && Math.abs(geometry.y) < 2, JSON.stringify(geometry));
    await until(() => evaluate('Boolean(' + ui(chart) + '?.width)'), 'the visible native chart canvas is painted');
    const bars = await evaluate(`(() => {
      const plot = ${ui(chart)}, context = plot.getContext('2d');
      return [Math.round(plot.width * .31), Math.round(plot.width * .746)].map(column =>
        Array.from({length:plot.height-50}, (_,row) => context.getImageData(column,row + 40,1,1).data)
          .filter(([r,g,b]) => r < 115 && g > r + 20 && b > g + 20).length);
    })()`);
    assert.ok(bars[0] > 100 && bars[1] > bars[0] * 1.4 && bars[1] < bars[0] * 1.6, 'rendered the 300:450 authored series cache ' + bars);
    await shot('xlsx-71-pivot-and-slicer-' + suffix);
  }

  await resize(1700, 1050);
  await openOffice(pivotRenderingFixture, grid);
  const original = readFileSync(native);
  await verify('original');
  await position('E3', 8);
  await hit('edit the anchored native chart', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'mount the native editing surface');
  await hit('select the editable chart object', '.worksheet-drawing[aria-label="ShipmentPivotChart"]');
  await hit('open Chart Format', '.document-ribbon [role=tab][aria-label="图表格式"]');
  await hit('open the real chart position form', '.document-ribbon button[aria-label="位置与尺寸"]');
  await valueOf('.form-popover input[aria-label="起始行"]', '4');
  await valueOf('.form-popover input[aria-label="起始列"]', '6');
  await hit('write the native chart anchor', '.form-popover button[type=submit]');
  await waitForForm();
  await position('F4', 8);
  await saveDocument();
  assertSavedPivotRendering(original, readFileSync(native), 76_200);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(native, join(savedChecklistSamples, pivotRenderingFixture));
  }
  await reopenSavedOffice(pivotRenderingFixture, grid);
  await verify('reopened');
  await position('F4', 8);
  await toggleMax(false);
  await resize(1280, 900);
  passed('XLSX-R051', 'XLSX-R052', 'XLSX-R053', 'XLSX-R057', 'XLSX-R058');
}
