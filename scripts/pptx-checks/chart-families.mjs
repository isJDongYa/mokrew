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
import { writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { cases, data } from '../pptx-chart-family-cases.mjs';
import { verifyParts } from './support/verify-parts.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, rejectEdit, writeCopy } from './support/native-edits.mjs';

const { read: sample, output, build } = decks('chart-families');
const { createPptxDocumentSession } = await runtime();
const fixture = 'pptx-07-tables-and-charts.pptx';
const original = sample(fixture);
const open = (bytes = original) => createPptxDocumentSession(fixture, bytes);
const first = doc => doc.ast().presentation.slides[0];
const chart = doc => first(doc).elements.find(shape => shape.id === '9001');
const signature = node => ({
  chartType: node.chartType, axes: node.axes, plotAxisIds: node.plotAxisIds, direction: node.direction,
  options: node.plotOptions, series: node.series, workbook: { ...node.workbookAst.sheets[0].cells },
});
const edit = (doc, delta) => {
  const before = chart(doc);
  const changed = before.series.map(({ index, values, xValues, bubbleSizes }) => ({
    index, values: values.map((v,i) => i ? v : v + delta),
    ...(xValues ? { xValues: xValues.map((v,i) => i ? v : v + delta) } : {}),
    ...(bubbleSizes.length ? { bubbleSizes: bubbleSizes.map((v,i) => i ? v : v + delta) } : {}),
  }));
  const cmd = { kind: 'presentation.setChartData', shapeId: before.id, slideId: first(doc).id, series: changed };
  applyWithHistory(doc,cmd);
  const after = chart(doc);
  const cells = after.workbookAst.sheets[0].cells;
  assert.equal(cells.B2.value, changed[0].values[0]);
  if (changed[0].xValues) assert.equal(cells.A2.value, changed[0].xValues[0]);
  if (changed[0].bubbleSizes) assert.equal(cells.C2.value, changed[0].bubbleSizes[0]);
  return signature(after);
};
function save(doc, name) {
  const path = join(output, name + '.pptx');
  const bytes = writeCopy(doc,path,'full');
  const parts = unzipSync(bytes);
  const node = chart(doc);
  const sheet = unzipSync(parts[node.sourceWorkbook.partPath])['xl/worksheets/sheet1.xml'];
  const chartPart = parts[node.partPath];
  const xml = Buffer.from(chartPart).toString();
  assert.ok(xml.includes('<c:' + node.chartType + 'Chart>'));
  const rels = Buffer.from(parts['ppt/charts/_rels/' + basename(node.partPath) + '.rels']).toString();
  assert.ok(rels.includes(basename(node.sourceWorkbook.partPath)));
  assert.ok(Buffer.from(parts['ppt/slides/_rels/slide1.xml.rels']).toString().includes(basename(node.partPath)));
  if (node.chartType === 'stock') {
    assert.ok(xml.includes('<c:dateAx>') && xml.includes('<c:hiLowLines'));
    assert.equal(xml.includes('<c:upDownBars>'), node.series.length === 4);
  }
  if (node.chartType === 'area' || node.plotOptions.radarStyle === 'filled') assert.ok(xml.includes('<a:solidFill>'));
  if (!name.startsWith('AB-') && (node.chartType === 'line' || node.chartType === 'bubble' || node.plotOptions.radarStyle === 'filled')) {
    const points = (node.series[0].sources.values ?? node.series[0].sources.yValues).cache.levels[0];
    assert.deepEqual(points.map(point => point.index), [0,2,3]);
    if (node.chartType === 'line') assert.equal(points[1].value, '0');
  }
  return { bytes, digest: { file:name+'.pptx', chart:node.partPath, workbook:node.sourceWorkbook.partPath, slide:first(doc).partPath, sha256: sha(bytes), chartSHA256: sha(chartPart), sheetSHA256: sha(sheet) } };
}
const report = [], dispatch = [];
for (const chartType of new Set(cases.map(entry => entry[1]))) {
  const deck = open();
  try {
    const ast = deck.ast();
    const input = { kind: 'presentation.addChart', slideId: first(deck).id, shapeId: '9001', chartType,
      bounds: { x: 400000, y: 700000, width: 5400000, height: 2800000 }, series: [data('A & B', [1,3], ['A','B'])] };
    if (['scatter','bubble','stock','surface'].includes(chartType)) {
      rejectEdit(deck,input,/xValues|Stock series|Surface charts/u);
      assert.strictEqual(deck.ast(), ast);
      assert.equal(deck.state().dirty, false);
      dispatch.push({ chartType, result: 'requires dimensional data', unchanged: true });
    } else {
      applyWithHistory(deck,input);
      const saved = save(deck, 'AB-' + chartType);
      const cold = open(saved.bytes);
      try { assert.deepEqual(signature(chart(cold)), signature(chart(deck))) } finally { cold.close() }
      dispatch.push({ chartType, result: 'AB 1,3', ...saved.digest });
    }
  } finally { deck.close() }
}
for (const [i, [number, chartType, series, options]] of cases.entries()) {
  const id = 'CTY-' + number, name = id + '-' + i;
  console.log(name, chartType);
  const deck = open();
  let firstSave, expected;
  try {
    const start = deck.ast();
    const insert = { kind: 'presentation.addChart', slideId: first(deck).id, shapeId: '9001', chartType,
      title: '折线 & 业务 ' + id, bounds: { x: 400000, y: 700000, width: 5400000, height: 2800000 }, series, ...options };
    assert.equal(deck.preflight(insert).changed, true);
    assert.strictEqual(deck.ast(), start);
    assert.equal(deck.state().dirty, false);
    deck.apply(insert);
    const node = chart(deck);
    assert.equal(node.chartType, chartType);
    assert.equal(node.editableData, true);
    assert.equal(node.series.length, series.length);
    if (['pie','doughnut'].includes(chartType)) assert.ok(!node.axes);
    else {
      assert.deepEqual(node.plotAxisIds, node.axes.map(axis => axis.id));
      assert.ok(node.axes.every(axis => node.axes.some(other => other.id === axis.crossAxisId && other !== axis)));
    }
    if (node.chartType === 'scatter') assert.deepEqual(node.axes.map(a => [a.type, a.minimum, a.maximum]),
      [['value',-2,15],['value',0,12]]);
    if (node.chartType === 'surface') assert.deepEqual(node.axes.map(a => a.type), ['category','value','series']);
    deck.undo();
    assert.equal(chart(deck), undefined);
    assert.equal(deck.state().dirty, false);
    deck.redo();
    assert.deepEqual(signature(chart(deck)), signature(node));
    expected = edit(deck, 1);
    firstSave = save(deck, name);
  } finally { deck.close() }
  const cold = open(firstSave.bytes);
  let secondSave;
  try {
    assert.equal(chart(cold).editableData, true);
    assert.deepEqual(signature(chart(cold)), expected);
    expected = edit(cold, 2);
    secondSave = save(cold, name + '-reedit');
  } finally { cold.close() }
  const again = open(secondSave.bytes);
  try {
    assert.deepEqual(signature(chart(again)), expected);
    report.push({ id, chartType, options, axes: chart(again).axes, series: series.length,
      preflight: true, nativeHistory: true, firstSave: firstSave.digest, reedited: secondSave.digest });
  } finally { again.close() }
}
assert.equal(report.length,14);
assert.equal(dispatch.length,10);
writeFileSync(join(output,'charts.json'), JSON.stringify({build,fixture,sha256:sha(original),dispatch,cases:report},null,2)+'\n');
verifyParts('chart-family-parts',[output]);
