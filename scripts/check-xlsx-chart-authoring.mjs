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
import { strFromU8, unzipSync } from 'fflate';

export const chartAuthoringFixture = 'xlsx-74-native-chart-authoring.xlsx';
export const xlsxChartCases = [
  ['XLSX-E245', 'Column case', 'bar', 'Shipment columns', 'barChart'],
  ['XLSX-E246', 'Bar case', 'horizontalBar', 'Shipment bars', 'barChart'],
  ['XLSX-E247', 'Line case', 'line', 'Shipment line', 'lineChart'],
  ['XLSX-E248', 'Pie case', 'pie', 'Shipment mix', 'pieChart'],
  ['XLSX-E249', 'Area case', 'area', 'Shipment area', 'areaChart'],
  ['XLSX-E250', 'Scatter case', 'scatter', 'Shipment observations', 'scatterChart'],
];

export const categorySource = (sheet, type) => "'" + sheet + "'!$" + (type === 'scatter' ? 'C$4:$C' : 'A$4:$A') + '$7';
export const valueSource = sheet => "'" + sheet + "'!$B$4:$B$7";
export const pivotTitle = 'Shipment totals PivotChart';
export const revisedSeriesName = 'Approved forecast';

export function assertChartAuthoringArchive(beforeBytes, afterBytes, caseName) {
  const before = unzipSync(beforeBytes), after = unzipSync(afterBytes);
  const charts = Object.keys(after).filter(path => /^xl\/charts\/chart\d+\.xml$/u.test(path));
  assert.equal(charts.length, 7);
  assert.equal(Object.keys(before).filter(path => path.startsWith('xl/charts/')).length, 0);
  for (const [, , type, title, tag] of xlsxChartCases) {
    const part = charts.map(path => strFromU8(after[path])).find(xml => xml.includes(title));
    assert.ok(part, title);
    assert.ok(part.includes('<c:' + tag + '>'), title);
    assert.match(part, /<c:numCache>/u);
    if (type === 'bar' || type === 'horizontalBar') assert.ok(part.includes('val="' + (type === 'bar' ? 'col' : 'bar') + '"'));
    if (type === 'scatter') {
      assert.match(part, /<c:scatterStyle val="marker"\/><c:ser>/u);
      assert.equal((part.match(/<c:valAx>/gu) ?? []).length, 2);
    }
    if (type === 'bar') {
      assert.ok(part.includes(revisedSeriesName));
      assert.match(part, /Revised data.*?\$A\$4:\$A\$7/u);
      assert.match(part, /Revised data.*?\$B\$4:\$B\$7/u);
    }
  }
  const pivot = charts.map(path => strFromU8(after[path])).find(xml => xml.includes(pivotTitle));
  assert.ok(pivot.includes('<c:pivotSource><c:name>[' + caseName + ']Pivot case!ShipmentTotals</c:name><c:fmtId val="0"/>'));
  assert.match(pivot, /Pivot case.*?\$B\$5:\$B\$8/u);
  assert.match(pivot, /Pivot case.*?\$C\$5:\$C\$8/u);
  const table = Object.keys(after).find(path => /^xl\/pivotTables\/[^/]+\.xml$/u.test(path));
  assert.match(strFromU8(after[table]), /<[^<>]*chartFormat chart="0" format="0" series="1">/u);
  for (const cache of Object.keys(before).filter(path => path.startsWith('xl/pivotCache/'))) assert.deepEqual(after[cache], before[cache], cache);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-chart-authoring');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path = join(fixtures, chartAuthoringFixture);
  const data = readFileSync(path);
  const source = open(path, data);
  const sheet = name => source.ast().workbook.sheets.find(item => item.name === name).id;
  const outline = book => book.readWorkbookView({ view: 'workbench' }).workbook.sheets;
  const chart = (book, name) => outline(book).find(item => item.name === name).drawings.find(item => item.chart);
  const anchor = { kind: 'oneCell', from: { row: 3, column: 5 }, width: 300, height: 180 };

  for (const [, name, chartType, title] of xlsxChartCases) {
    source.apply({ kind: 'sheet.addChart', sheetId: sheet(name), name: title, title, chartType,
      categoriesFormula: categorySource(name, chartType), valuesFormula: valueSource(name),
      seriesName: 'Observed shipments', legend: chartType === 'bar', anchor });
  }
  const originalColumn = chart(source, 'Column case');
  assert.deepEqual(originalColumn.chart.plots[0].series[0].values, [3, 9, 6, 12]);
  assert.throws(() => source.apply({ kind: 'sheet.updateChartSeries', sheetId: sheet('Column case'), drawingId: originalColumn.id,
    seriesIndex: 0, valuesFormula: '[outside.xlsx]Data!A1:A4' }), /existing worksheet cell ranges/u);
  source.apply({ kind: 'sheet.updateChartSeries', sheetId: sheet('Column case'), drawingId: originalColumn.id, seriesIndex: 0,
    categoriesFormula: categorySource('Revised data'), valuesFormula: valueSource('Revised data'), seriesName: revisedSeriesName });
  source.apply({ kind: 'sheet.createPivotChart', sheetId: sheet('Pivot case'), cell: 'B4', name: pivotTitle, title: pivotTitle, chartType: 'bar', anchor });

  const bytes = source.save();
  assertChartAuthoringArchive(data, bytes, chartAuthoringFixture);
  const reopened = open(path, bytes);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, chartAuthoringFixture), bytes);

  const simpleCharts = [['Harbor','Delta','Ridge','Meadow'], [3,9,6,12]];
  for (const [id, name, type, title] of xlsxChartCases) test(id + ' creates and reopens the native ' + name.toLowerCase(), () => {
    const model = chart(reopened, name);
    assert.equal(model.chart.title, title);
    assert.equal(model.anchor.from.column, 5);
    const plot = model.chart.plots[0];
    if (type === 'bar' || type === 'horizontalBar') assert.equal(plot.direction, type === 'bar' ? 'column' : 'bar');
    if (type === 'scatter') {
      assert.deepEqual(plot.series[0].xValues, [1, 4, 5, 12]);
      assert.deepEqual(plot.series[0].yValues, [3, 9, 6, 12]);
    } else if (type !== 'bar') {
      assert.deepEqual([plot.series[0].categories, plot.series[0].values], simpleCharts);
    }
  });

  test('XLSX-E217 creates a native visible PivotChart with preserved report-owned cache and format association', () => {
    const model = chart(reopened, 'Pivot case');
    assert.equal(model.chart.title, pivotTitle);
    const series = model.chart.plots[0].series[0];
    assert.deepEqual(Object.fromEntries(series.categories.map((name, index) => [name, series.values[index]])),
      { Harbor: 17, Delta: 17, Ridge: 14, Meadow: 17 });
    const pivot = reopened.readWorkbookView({ view: 'pivotDetails', sheet: sheet('Pivot case'), cell: 'B4' });
    assert.equal(pivot.charts[0].name, 'ShipmentTotals');
    assert.deepEqual(pivot.charts[0].formats, [{ chart: 0, format: 0, series: true }]);
  });

  test('XLSX-E256 applies a selected worksheet range to both axes and saves its regenerated chart caches', () => {
    const series = chart(reopened, 'Column case').chart.plots[0].series[0];
    assert.equal(series.categoryFormula, categorySource('Revised data'));
    assert.equal(series.valueFormula, valueSource('Revised data'));
    assert.deepEqual(series.categories, ['North', 'South', 'West', 'East']);
    assert.deepEqual(series.values, [14, 4, 8, 2]);
  });

  test('XLSX-E257 edits a real series name and reopens it with its true native legend', () => {
    const column = chart(reopened, 'Column case').chart;
    assert.equal(column.seriesLegend, true);
    assert.equal(column.plots[0].series[0].name, revisedSeriesName);
    assert.equal(column.legend.position, 'bottom');
  });
}
