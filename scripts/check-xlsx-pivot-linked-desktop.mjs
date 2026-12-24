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
import { assertPivotLinksPreserved, pivotLinkedFixture } from './check-xlsx-pivot-linked.mjs';

export const pivotLinkedFixtures = [pivotLinkedFixture];

export async function verifyShipmentColumns({ evaluate, until }, canvas) {
  await until(() => evaluate(canvas + '?.getBoundingClientRect().width >= 300'), 'paint the PivotChart in the worksheet');
  const bars = await evaluate(`(() => {
    const plot = ${canvas}, context = plot.getContext('2d');
    return [Math.round(plot.width * .31), Math.round(plot.width * .746)].map(column =>
      Array.from({length:plot.height-50}, (_,row) => context.getImageData(column,row + 40,1,1).data)
        // The authored series fill in this fixture is sRGB 297B80.
        .filter(([r,g,b]) => r===41 && g===123 && b===128).length);
  })()`);
  assert.ok(bars[0] > 100 && bars[1] > bars[0] * 1.4 && bars[1] < bars[0] * 1.6, 'painted column ratio 300:450, observed ' + bars);
}

export async function checkXlsxPivotLinked({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit, click,
  resize, toggleMax, pressEnter, gridValue, project, savedChecklistSamples, passed }) {
  const grid = '.worksheet-grid';
  const formula = '.worksheet-formula';
  const namebox = formula + ' > input:first-child';
  const td = cell => grid + ' td[data-cell=' + JSON.stringify(cell) + ']';
  const chart = '.worksheet-drawing canvas[aria-label="Shipment totals by department"]';
  const pane = '.sheet-pivot-details';
  const label = '.document-ribbon [role=tab][aria-label="插入"]';
  const details = '.document-ribbon button[aria-label="透视表详情"]:not(:disabled)';
  const native = join(project, pivotLinkedFixture);

  async function edit() {
    await hit('switch the workbook to native edit mode', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'show the native XLSX editing surface');
  }
  async function select(address) {
    await pressEnter(namebox, address);
    await until(() => evaluate('Boolean(' + ui(td(address) + '.worksheet-active-cell') + ')'), 'select ' + address);
  }
  async function panel(name) {
    await hit('open native PivotTable details from the Insert ribbon', details);
    await until(() => evaluate(ui(pane + ' .sheet-pivot-summary') + '?.textContent.includes(' + JSON.stringify(name) + ')'),
      'paint PivotTable data for ' + name);
  }
  async function visibleSection(selector, screenshot, values) {
    const section = ui(pane + ' ' + selector);
    await until(() => evaluate('Boolean(' + section + ')'), 'paint ' + selector);
    const text = await evaluate(section + '.textContent');
    for (const value of values) assert.ok(text.includes(value), value + ' in ' + text);
    if (screenshot) {
      await evaluate(section + '.scrollIntoView({block: "nearest"})');
      await until(() => evaluate(ui(pane) + '?.getAnimations().every(animation => animation.playState === "finished")'),
        'paint full-opacity PivotTable details');
      await shot(screenshot);
    }
  }
  async function paintedChart(suffix) {
    await gridValue('Outline report', 'D5', '300');
    await gridValue('Outline report', 'D7', '450');
    await verifyShipmentColumns({ evaluate, until }, ui(chart));
    await shot('xlsx-63-native-pivot-chart-' + suffix);
  }
  async function reportLinks(suffix) {
    await select('B4');
    await panel('ShipmentOutline');
    await visibleSection('.sheet-pivot-charts', 'xlsx-63-chart-link-' + suffix,
      ['Outline report!ShipmentOutline', '图表格式编号7']);
    await visibleSection('.sheet-pivot-slicers', 'xlsx-63-slicer-cache-' + suffix,
      ['Department selector', 'Compact report · ShipmentCompact', 'Outline report · ShipmentOutline', '已选East', '未选North']);
    await visibleSection('.sheet-pivot-timelines', 'xlsx-63-timeline-range-' + suffix,
      ['Shipment window', '2026-01-08 – 2026-02-02', '2026-01-01 – 2026-02-11', '月 · 2026-01-01', 'Tabular report · ShipmentTabular']);
    await click(pane + ' header button');
  }

  await resize(1700, 1050);
  await openOffice(pivotLinkedFixture, grid);
  const original = readFileSync(native);
  await paintedChart('original');
  await edit();
  await hit('open the PivotTable tools in the Insert ribbon', label);
  await reportLinks('original');
  await gridValue('Compact report', 'B4', 'Department and category');
  await select('B4');
  await panel('ShipmentCompact');
  await visibleSection('.sheet-pivot-slicers', undefined, ['ShipmentCompact', 'ShipmentOutline']);
  assert.equal(await evaluate('Boolean(' + ui(pane + ' .sheet-pivot-timelines') + ')'), false);
  await click(pane + ' header button');
  await gridValue('Tabular report', 'D6', '200–299');
  await select('C4');
  await panel('ShipmentTabular');
  await visibleSection('.sheet-pivot-timelines', undefined, ['ShipmentOutline', 'ShipmentTabular']);
  assert.equal(await evaluate('Boolean(' + ui(pane + ' .sheet-pivot-slicers') + ')'), false);
  await click(pane + ' header button');
  await gridValue('Formula checks', 'E2');
  await select('E2');
  await pressEnter(formula + ' > .worksheet-formula-input', '1');
  await until(() => evaluate(ui(td('E2')) + '?.textContent === "1"'), 'paint the native worksheet cell edit');
  await saveDocument();
  assertPivotLinksPreserved(original, readFileSync(native));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(native, join(savedChecklistSamples, pivotLinkedFixture));
  }

  await reopenSavedOffice(pivotLinkedFixture, grid);
  await gridValue('Formula checks', 'E2', '1');
  await paintedChart('reopened');
  await edit();
  await hit('open the PivotTable tools in the reopened book', label);
  await reportLinks('reopened');
  await toggleMax(false);
  await resize(1280, 900);
  passed('XLSX-P221', 'XLSX-P222', 'XLSX-P223');
}
