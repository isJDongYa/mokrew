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

export const chartFormatFixture = 'xlsx-88-chart-axes-and-elements.xlsx';
export const dualChartTitle = 'Output and projected demand';
export const elementsChartTitle = 'Observations and uncertainty';
export const primaryBounds = [2,14];
export const secondaryBounds = [10,90];

export function verifyChartFormatArchive(sourceBytes, copiedBytes) {
  const before = unzipSync(sourceBytes), after = unzipSync(copiedBytes);
  const graph = strFromU8(after['xl/charts/chart1.xml']);
  const parts = [...graph.matchAll(/<c:valAx><c:axId val="(\d+)"\/><c:scaling><c:orientation val="minMax"\/><c:max val="(\d+)"\/><c:min val="(\d+)"\/><\/c:scaling><c:delete val="0"\/><c:axPos val="([lr])"\//gu)];
  assert.deepEqual(parts.map(([, ,max,min,position]) => [Number(min),Number(max),position]), [[2,14,'l'],[10,90,'r']]);
  const line = graph.match(/<c:lineChart>.*?<\/c:lineChart>/u)[0];
  const column = graph.match(/<c:barChart>.*?<\/c:barChart>/u)[0];
  assert.ok(line.includes('<c:axId val="' + parts[1][1] + '"/>'));
  assert.ok(column.includes('<c:axId val="' + parts[0][1] + '"/>'));
  const other = strFromU8(after['xl/charts/chart2.xml']);
  assert.match(other, /<c:legend><c:legendPos val="r"\/><\/c:legend>/u);
  assert.match(other, /<c:dLbls><c:dLblPos val="t"\/><c:showVal val="1"\/><c:showCatName val="1"\/><\/c:dLbls>/u);
  assert.match(other, /<c:errBars><c:errDir val="y"\/><c:errBarType val="both"\/><c:errValType val="fixedVal"\/><c:noEndCap val="0"\/><c:val val="2"\/><\/c:errBars>/u);
  for (const name of Object.keys(before).filter(part => /^xl\/(?:drawings|worksheets)\//u.test(part))) {
    assert.deepEqual(after[name], before[name], name);
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-chart-format');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path = join(fixtures, chartFormatFixture);
  const original = readFileSync(path);
  const source = open(path, original);
  const sheet = name => source.ast().workbook.sheets.find(item => item.name === name).id;
  const drawing = (book, label) => book.readWorkbookView({ view:'workbench' }).workbook.sheets.find(item => item.name === label).drawings[0];
  const apply = (command, label, options) => source.apply({ kind:'sheet.'+command,sheetId:sheet(label),drawingId:drawing(source,label).id,...options });
  const prior = drawing(source,'Dual scale').chart;
  assert.equal(prior.axes.filter(axis => axis.type === 'value').length,1);
  assert.deepEqual(prior.plots[0].axisIds,prior.plots[1].axisIds);
  apply('setChartSecondaryAxis','Dual scale',{ seriesIndex:1,secondary:true });
  const withSecondary = drawing(source,'Dual scale').chart;
  const left = withSecondary.axes.find(axis => axis.type === 'value' && axis.position === 'left');
  const right = withSecondary.axes.find(axis => axis.type === 'value' && axis.position === 'right');
  assert.notDeepEqual(withSecondary.plots[0].axisIds,withSecondary.plots[1].axisIds);
  const version = source.state().revision;
  assert.throws(() => apply('setChartAxisScale','Dual scale',{axisId:left.id,minimum:15,maximum:3}), /maximum must be greater/u);
  assert.equal(source.state().revision,version);
  apply('setChartAxisScale','Dual scale',{axisId:left.id,minimum:2,maximum:14});
  apply('setChartAxisScale','Dual scale',{axisId:right.id,minimum:10,maximum:90});
  assert.equal(drawing(source,'Series controls').chart.legend,undefined);
  apply('setChartLegend','Series controls',{position:'r'});
  apply('setChartDataLabels','Series controls',{seriesIndex:0,position:'t',showValue:true,showCategory:true});
  const labelState = drawing(source,'Series controls').chart.plots[0].series[0].dataLabels;
  assert.equal(labelState.showCategory,true);
  apply('setChartErrorBars','Series controls',{seriesIndex:0,amount:2,endCaps:true});
  const saved = source.save();
  const reopened = open(path,saved);
  verifyChartFormatArchive(original,saved);
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,chartFormatFixture),saved);
  test('XLSX-E258 adds a distinct right scale bound to exactly the selected demand line', () => {
    const dual = drawing(reopened,'Dual scale').chart;
    const [column,line] = dual.plots;
    assert.equal(column.axisIds[1],left.id);
    assert.equal(line.axisIds[1],right.id);
    assert.ok(dual.axes.find(axis => axis.id === right.crossesAxisId).hidden);
    assert.equal(dual.axes.find(axis => axis.id === right.crossesAxisId).crossesAxisId,right.id);
    assert.deepEqual(line.series[0].values,[20,60,30,70]);
    assert.deepEqual(column.series[0].values,[4,8,6,10]);
  });
  test('XLSX-E259 persists separate explicit primary and secondary value bounds', () => {
    const dual = drawing(reopened,'Dual scale').chart;
    assert.deepEqual(dual.axes.filter(axis => axis.type === 'value').map(axis => [axis.minimum,axis.maximum]),[primaryBounds,secondaryBounds]);
  });
  test('XLSX-E261 adds a right chart legend independently of data-series names', () => {
    const element = drawing(reopened,'Series controls').chart;
    assert.equal(element.legend.position,'right');
    assert.equal(element.plots[0].series[0].name,'Observed');
  });
  test('XLSX-E262 edits data-label position and the independently chosen category and value components', () => {
    const series = drawing(reopened,'Series controls').chart.plots[0].series[0];
    assert.deepEqual(series.dataLabels,labelState);
    assert.deepEqual([series.dataLabels.position,series.dataLabels.showValue,series.dataLabels.showCategory],['t',true,true]);
  });
  test('XLSX-E263 writes independent symmetric fixed-value error bars and their end caps', () => {
    const series = drawing(reopened,'Series controls').chart.plots[0].series[0];
    assert.deepEqual(series.errorBars,[{direction:'y',sign:'both',type:'fixedVal',amount:2,endCaps:true}]);
  });
}
