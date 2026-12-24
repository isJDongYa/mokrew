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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const pivotLinkedFixture = 'xlsx-63-pivot-chart-slicers-and-timeline.xlsx';
export function assertPivotLinksPreserved(bytesBefore, bytesAfter) {
  const before = unzipSync(bytesBefore), after = unzipSync(bytesAfter);
  const links = Object.keys(before).filter(part => /^xl\/(?:charts|drawings|pivotCache|pivotTables|slicers|slicerCaches|timelines|timelineCaches|tables)\//u.test(part)
    || part === 'xl/workbook.xml' || part === 'xl/_rels/workbook.xml.rels' || part === 'xl/worksheets/_rels/sheet4.xml.rels');
  assert.equal(links.length, 22);
  for (const part of links) assert.deepEqual(after[part], before[part], part);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const directory = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-pivot-linked');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const engine = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(engine));
  const file = join(directory, pivotLinkedFixture);
  const bytes = readFileSync(file);
  const source = open(file, bytes);
  const sheet = name => source.ast().workbook.sheets.find(item => item.name === name).id;
  const reports = [['Compact report', 'B4'], ['Outline report', 'B4'], ['Tabular report', 'C4']];
  const inspect = (book, [name, cell]) => book.readWorkbookView({ view: 'pivotDetails', sheet: sheet(name), cell });
  const metadata = reports.map(report => inspect(source, report));

  source.apply({ kind: 'sheet.setTypedCell', sheetId: sheet('Formula checks'), cell: 'E2', content: { kind: 'number', value: 1 } });
  const saved = source.save();
  const reopened = open(file, saved);
  const [compact, outline, tabular] = reports.map(report => inspect(reopened, report));
  assert.deepEqual([compact, outline, tabular], metadata);
  assert.equal(reopened.ast().worksheets.get(sheet('Formula checks')).cells.find(cell => cell.reference === 'E2').content.value, 1);
  assertPivotLinksPreserved(bytes, saved);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, pivotLinkedFixture), saved);

  test('XLSX-P221 binds and preserves the native PivotChart to exactly its named report and its chart format', () => {
    assert.deepEqual(compact.charts, []);
    assert.deepEqual(tabular.charts, []);
    assert.equal(outline.charts.length, 1);
    assert.deepEqual(outline.charts[0], {
      source: '[' + pivotLinkedFixture + ']Outline report!ShipmentOutline',
      book: pivotLinkedFixture, sheet: 'Outline report', name: 'ShipmentOutline', externalPath: false,
      worksheetPivot: true, chartPart: 'xl/charts/chart1.xml', sheetPart: 'xl/worksheets/sheet4.xml',
      formatId: 7, sheetName: 'Outline report', formats: [{ chart: 7, format: 0, series: true }],
    });
    const chart = reopened.ast().preview.workbook.sheets.find(item => item.name === 'Outline report').drawings[0].chart;
    assert.equal(chart.title, 'Shipment totals by department');
    assert.deepEqual(chart.plots[0].series[0].categories, ['East', 'North']);
    assert.deepEqual(chart.plots[0].series[0].values, [300, 450]);

    const packageCopy = unzipSync(saved);
    const chartPart = outline.charts[0].chartPart;
    packageCopy[chartPart] = strToU8(strFromU8(packageCopy[chartPart]).replace('[' + pivotLinkedFixture + ']', '[outside.xlsx]'));
    const outside = open(file, zipSync(packageCopy));
    assert.deepEqual(inspect(outside, reports[1]).charts, []);
    assert.equal(outside.ast().workbook.advancedData.pivotLinks.charts[0].book, 'outside.xlsx');
  });

  test('XLSX-P222 resolves the slicer by workbook sheet IDs and resolves item indexes through its tabular cache', () => {
    assert.equal(outline.slicers.length, 1);
    assert.deepEqual(compact.slicers, outline.slicers);
    assert.deepEqual(tabular.slicers, []);
    const slicer = outline.slicers[0];
    assert.equal(slicer.kind, 'tabular');
    assert.equal(slicer.extensionCacheId, 9101);
    assert.equal(slicer.cacheId, 901);
    assert.equal(slicer.field, 'Department');
    assert.deepEqual(slicer.references, [
      { sheetId: 34, name: 'ShipmentCompact', sheetName: 'Compact report' },
      { sheetId: 80, name: 'ShipmentOutline', sheetName: 'Outline report' },
    ]);
    assert.deepEqual(slicer.items, [
      { index: 1, selected: false, noData: false, value: 'North' },
      { index: 0, selected: true, noData: false, value: 'East' },
    ]);
    assert.deepEqual(slicer.views.map(view => [view.sheetName, view.name, view.caption]), [['Outline report', 'DepartmentSelector', 'Department selector']]);
  });

  test('XLSX-P223 reads the distinct timeline cache relationship, selection, allowed span and display level', () => {
    assert.deepEqual(compact.timelines, []);
    assert.equal(outline.timelines.length, 1);
    assert.deepEqual(tabular.timelines, outline.timelines);
    const timeline = outline.timelines[0];
    assert.equal(timeline.cacheId, 902);
    assert.equal(timeline.extensionCacheId, 9102);
    assert.equal(timeline.filter, 'dateBetween');
    assert.equal(timeline.singleRange, true);
    assert.deepEqual(timeline.selection, { start: '2026-01-08T00:00:00', end: '2026-02-02T00:00:00' });
    assert.deepEqual(timeline.bounds, { start: '2026-01-01T00:00:00', end: '2026-02-11T00:00:00' });
    assert.deepEqual(timeline.references, [
      { sheetId: 80, name: 'ShipmentOutline', sheetName: 'Outline report' },
      { sheetId: 119, name: 'ShipmentTabular', sheetName: 'Tabular report' },
    ]);
    assert.deepEqual(timeline.views.map(view => [view.level, view.selectionLevel, view.scrollPosition, view.caption]),
      [[2, 3, '2026-01-01T00:00:00', 'Shipment window']]);
    assert.deepEqual(reopened.ast().workbook.advancedData.pivotCacheDefinitions.map(cache => [cache.cacheId, cache.timelineData, cache.source.definedName]),
      [[901, false, 'ShipmentData'], [902, true, 'ShipmentData']]);
  });
}
