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

export const specializedChartFixture = 'xlsx-84-specialized-charts-and-axes.xlsx';
export const chartReference = (sheet,column) => "'" + sheet + "'!$" + column + '$4:$' + column + '$7';
export const specializedTitle = { radar: 'Regional balance', stock: 'Irregular market observations', combo: 'Shipments with forecast' };
export const calculatedEquation = 'y = 2x + 1';
export const authoredEquation = 'Verified fit: ' + calculatedEquation;

export function verifySpecializedChartArchive(beforeBytes, afterBytes) {
  const before = unzipSync(beforeBytes), after = unzipSync(afterBytes);
  const find = (source, title) => Object.keys(source).find(path => /^xl\/charts\/chart\d+\.xml$/u.test(path) && strFromU8(source[path]).includes(title));
  const xml = title => strFromU8(after[find(after, title)]);
  assert.equal(Object.keys(after).filter(path => /^xl\/charts\/chart\d+\.xml$/u.test(path)).length, 7);
  assert.match(xml(specializedTitle.radar), /<c:radarChart><c:radarStyle val="marker"\/>/u);
  assert.match(xml(specializedTitle.stock), /<c:stockChart>.*<c:hiLowLines\/>.*<\/c:stockChart>/u);
  assert.equal((xml(specializedTitle.stock).match(/<c:ser>/gu) ?? []).length, 3);
  assert.match(xml(specializedTitle.combo), /<c:barChart>.*<\/c:barChart><c:lineChart>.*<\/c:lineChart>/u);
  assert.match(xml('Retained conversion series'), /<c:lineChart>/u);
  assert.match(xml('Irregular posting dates'), /<c:dateAx>.*formatCode="yyyy-mm-dd".*<c:baseTimeUnit val="days"\/>/u);
  assert.match(xml('Linear measurements'), /<c:trendline><c:trendlineType val="linear"\/><c:dispEq val="1"\/><\/c:trendline>/u);
  const original = find(before, 'Verified author equation');
  assert.deepEqual(after[original], before[original]);
  for (const name of Object.keys(before).filter(path => path.startsWith('xl/drawings/'))) assert.deepEqual(after[name], before[name], name);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-specialized-charts');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path = join(fixtures, specializedChartFixture);
  const bytes = readFileSync(path);
  const original = open(path, bytes);
  const sheet = name => original.ast().workbook.sheets.find(item => item.name === name).id;
  const chart = (book, name) => book.readWorkbookView({ view: 'workbench' }).workbook.sheets.find(item => item.name === name).drawings.find(item => item.chart);
  const apply = (kind, name, params) => original.apply({ kind, sheetId: sheet(name), ...params });
  const add = (name, chartType, extra = {}) => apply('sheet.addChart', name, {
    name: specializedTitle[chartType], title: specializedTitle[chartType], chartType, seriesName: 'Actual',
    categoriesFormula: chartReference(name, 'A'), valuesFormula: chartReference(name, 'B'),
    anchor: { kind: 'oneCell', from: { row: 3, column: 5 }, width: 300, height: 180 }, ...extra,
  });
  add('Radar case', 'radar');
  add('Stock case', 'stock', { seriesName: 'High', extraSeries: [{ name:'Low',valuesFormula:chartReference('Stock case','C') },
    { name:'Close',valuesFormula:chartReference('Stock case','D') }] });
  add('Combo case', 'combo', { extraSeries: [{ name:'Forecast', valuesFormula:chartReference('Combo case','C') }], legend: true });
  const changed = chart(original, 'Type convert');
  const initial = changed.chart.plots[0].series[0];
  apply('sheet.setChartType', 'Type convert', { drawingId: changed.id, chartType: 'line' });

  const axis = chart(original, 'Date-axis case');
  assert.equal(axis.chart.axes[0].type, 'category');
  apply('sheet.setChartCategoryAxis', 'Date-axis case', { drawingId: axis.id, categoryAxis: 'date' });
  assert.equal(chart(original, 'Date-axis case').chart.axes[0].type, 'date');
  apply('sheet.setChartCategoryAxis', 'Date-axis case', { drawingId: axis.id, categoryAxis: 'category' });
  assert.equal(chart(original, 'Date-axis case').chart.axes[0].type, 'category');
  apply('sheet.setChartCategoryAxis', 'Date-axis case', { drawingId: axis.id, categoryAxis: 'date' });

  const trend = chart(original, 'Trendline case');
  assert.equal(trend.chart.plots[0].series[0].trendlines, undefined);
  apply('sheet.setChartTrendline', 'Trendline case', { drawingId: trend.id, seriesIndex: 0, displayEquation: false });
  const fit = open(path, original.save());
  assert.deepEqual(chart(fit, 'Trendline case').chart.plots[0].series[0].trendlines.map(t => [t.type,t.displayEquation]), [['linear',false]]);
  apply('sheet.setChartTrendline', 'Trendline case', { drawingId: trend.id, seriesIndex: 0, displayEquation: true });

  const saved = original.save();
  verifySpecializedChartArchive(bytes, saved);
  const reopened = open(path, saved);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, specializedChartFixture), saved);

  test('XLSX-E251 creates and reopens a native radar polygon series', () => {
    const plot = chart(reopened, 'Radar case').chart.plots[0];
    assert.equal(plot.type, 'radar');
    assert.equal(plot.radarStyle, 'marker');
    assert.deepEqual(plot.series[0].categories, ['Harbor','Delta','Ridge','Meadow']);
    assert.deepEqual(plot.series[0].values, [3,9,6,12]);
  });
  test('XLSX-E252 creates a native high-low-close chart with dates and three distinct series', () => {
    const stock = chart(reopened, 'Stock case').chart;
    assert.equal(stock.plots[0].type, 'stock');
    assert.deepEqual(stock.plots[0].series.map(series => [series.name,series.values]),
      [['High',[25,33,27,39]],['Low',[13,15,14,20]],['Close',[20,27,17,33]]]);
    assert.deepEqual(stock.plots[0].series[0].categories, [46023,46028,46048,46055]);
    assert.equal(stock.axes[0].type, 'date');
  });
  test('XLSX-E253 combines a real column plot and line plot against shared axes', () => {
    const [column, line] = chart(reopened, 'Combo case').chart.plots;
    assert.equal(column.direction, 'column');
    assert.equal(line.type, 'line');
    assert.deepEqual(column.axisIds, line.axisIds);
    assert.deepEqual(column.series[0].values, [4,8,6,11]);
    assert.deepEqual(line.series[0].values, [3,5,9,10]);
  });
  test('XLSX-E254 changes a chart family and preserves the existing data and drawing anchor', () => {
    const result = chart(reopened, 'Type convert');
    assert.equal(result.id, changed.id);
    assert.deepEqual(result.anchor, changed.anchor);
    assert.equal(result.chart.plots[0].type, 'line');
    assert.deepEqual(result.chart.plots[0].series[0], initial);
  });
  test('XLSX-R059 reads native category and calendar axes with their original formats', () => {
    assert.equal(chart(reopened, 'Type convert').chart.axes[0].type, 'category');
    const interval = chart(reopened, 'Date-axis case').chart.axes[0];
    assert.equal(interval.type, 'date');
    assert.equal(interval.numberFormat, 'yyyy-mm-dd');
  });
  test('XLSX-E260 persists an actual native date axis and numeric category cache through toggling', () => {
    const interval = chart(reopened, 'Date-axis case').chart;
    assert.equal(interval.axes[0].type, 'date');
    assert.deepEqual(interval.plots[0].series[0].categories, [46023,46028,46048,46055]);
    assert.equal(interval.plots[0].series[0].categoryFormula, chartReference('Date-axis case','A'));
  });
  test('XLSX-E264 inserts and preserves the requested native linear trendline', () => {
    const series = chart(reopened, 'Trendline case').chart.plots[0].series[0];
    assert.deepEqual(series.trendlines.map(t => t.type), ['linear']);
    assert.deepEqual(series.values, [3,5,7,9]);
  });
  test('XLSX-E265 writes a distinct display-equation decision on the native trendline', () => {
    assert.equal(chart(fit, 'Trendline case').chart.plots[0].series[0].trendlines[0].displayEquation,false);
    assert.equal(chart(reopened, 'Trendline case').chart.plots[0].series[0].trendlines[0].displayEquation,true);
  });
  test('XLSX-R060 reads the author’s native equation label independently of generated regression text', () => {
    const [line] = chart(reopened, 'Authored equations').chart.plots[0].series[0].trendlines;
    assert.equal(line.displayEquation,true);
    assert.equal(line.equationLabel,authoredEquation);
  });
}
