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
import { checkXlsxFormulas } from './check-xlsx-scalar-functions-desktop.mjs';
import { pivotMetadataCases, pivotMetadataFixtures } from './xlsx-pivot-metadata-cases.mjs';

export { pivotMetadataFixtures };

export async function checkXlsxPivotMetadata(context) {
  const { click, hit, evaluate, gridValue, pressEnter, shot, ui, until } = context;
  const report = '.sheet-pivot-details';
  const td = cell => '.worksheet-grid td[data-cell=' + JSON.stringify(cell) + ']';
  const insert = '.document-ribbon [role=tab][aria-label="插入"]';
  const details = '.document-ribbon button[aria-label="透视表详情"]:not(:disabled)';
  const nameBox = '.worksheet-formula > input:first-child';
  const close = () => click(report + ' header button');
  let pass = 0;
  async function choose(cell) {
    await pressEnter(nameBox, cell);
    await until(() => evaluate('Boolean(' + ui(td(cell) + '.worksheet-active-cell') + ')'), 'select report cell ' + cell);
  }
  async function show(name, mode) {
    await hit('open details from the Insert ribbon', details);
    const summary = report + ' .sheet-pivot-summary';
    await until(() => evaluate(ui(summary) + '?.textContent.includes(' + JSON.stringify(name) + ')'),
      'display native PivotTable details for ' + name);
    assert.ok(await evaluate(ui(summary) + '?.textContent.includes(' + JSON.stringify('布局' + mode) + ')'));
    const data = await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(report + ' [data-pivot-name]')
      + '), button => button.dataset.pivotName)');
    assert.deepEqual(data, ['ShipmentCompact', 'ShipmentOutline', 'ShipmentTabular']);
    const cache = ui(report + ' .sheet-pivot-cache');
    assert.ok(await evaluate(cache + '?.textContent.includes("缓存编号901") && ' + cache + '?.textContent.includes("Shipment source!A1:D5")'));
  }
  async function capture(name, section) {
    if (section) await evaluate(ui(report + ' ' + section) + '?.scrollIntoView({block: "end"})');
    await until(() => evaluate(ui(report) + '?.getAnimations().every(animation => animation.playState === "finished")'),
      'paint the full native PivotTable details pane');
    await shot(name + '-' + pass);
  }
  const wrapped = { ...context, passed: () => {} };
  await checkXlsxFormulas(wrapped, {
    cases: pivotMetadataCases,
    fixtures: pivotMetadataFixtures,
    async verifyArrayCells() {
      pass++;
      if (!await evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')')) {
        await hit('switch reopened report to native edit mode', 'button.document-mode[aria-label="编辑"]');
        await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'mount native worksheet editing');
      }
      await hit('open Insert tools for native PivotTable details', insert);
      await gridValue('Compact report', 'B6', 'Core');
      await gridValue('Compact report', 'B8', 'Special');
      await gridValue('Compact report', 'C9', '750');
      await choose('B4');
      await show('ShipmentCompact', '紧凑');
      assert.ok(await evaluate(ui(report + ' .sheet-pivot-groups') + '?.textContent.includes("Category bundles")'));
      await capture('xlsx-61-compact-layout');
      await hit('navigate to the outline report through its shared cache dependency', report + ' button[data-pivot-name=ShipmentOutline]');
      await until(() => evaluate(ui('.worksheet-tab[aria-label="Outline report"]') + '?.getAttribute("aria-selected") === "true" && '
        + ui(td('B4') + '.worksheet-active-cell') + '?.textContent === "Department"'), 'select the dependent outline report in the worksheet');
      await gridValue('Outline report', 'C6', 'January');
      await gridValue('Outline report', 'C8', 'February');
      await gridValue('Outline report', 'D9', '750');
      await show('ShipmentOutline', '大纲');
      const groups = ui(report + ' .sheet-pivot-groups');
      assert.ok(await evaluate(groups + '?.textContent.includes("Shipment months") && ' + groups + '?.textContent.includes("按月")'));
      assert.ok(await evaluate(groups + '?.textContent.includes("2026-01-01T00:00:00Z")'));
      await capture('xlsx-61-outline-month-groups', '.sheet-pivot-groups');
      await hit('navigate from the outline report to the tabular report on the same cache',
        report + ' button[data-pivot-name=ShipmentTabular]');
      await until(() => evaluate(ui('.worksheet-tab[aria-label="Tabular report"]') + '?.getAttribute("aria-selected") === "true" && '
        + ui(td('C4') + '.worksheet-active-cell') + '?.textContent === "Department"'), 'select the dependent tabular report');
      await gridValue('Tabular report', 'C5', 'East');
      await gridValue('Tabular report', 'C6', 'East');
      await gridValue('Tabular report', 'D6', '200–299');
      await gridValue('Tabular report', 'F9', '112.50');
      await gridValue('Tabular report', 'G8', '40.00%');
      await show('ShipmentTabular', '表格');
      const formulas = ui(report + ' .sheet-pivot-computations');
      assert.ok(await evaluate(formulas + '?.textContent.includes("Amount*0.15") && ' + formulas + '?.textContent.includes("A+B")'));
      assert.ok(await evaluate(formulas + '?.textContent.includes("占总计百分比") && ' + formulas + '?.textContent.includes("求和")'));
      assert.ok(await evaluate(groups + '?.textContent.includes("200–299") && ' + groups + '?.textContent.includes("×100")'));
      await capture('xlsx-61-tabular-measures-and-calculations', '.sheet-pivot-computations');
      await capture('xlsx-61-one-cache-all-dependent-reports', '.sheet-pivot-cache');
      await close();
      await gridValue('Formula checks', 'D5', '750');
    },
  });
  context.passed('XLSX-P215', 'XLSX-P216', 'XLSX-P217', 'XLSX-P220', 'XLSX-V020');
}
