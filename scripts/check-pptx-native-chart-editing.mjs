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
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';

const test1 = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-native-chart-editing');
const runtime = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(runtime, 'session.js')));
const { parsePptxDocument } = await import(pathToFileURL(join(runtime, 'parser/document.js')));
const { applyPptxTransaction } = await import(pathToFileURL(join(runtime, 'editor/transaction.js')));
const insertionFixture = 'pptx-07-tables-and-charts.pptx';
const authoringFixture = 'regressions/pptx-98-native-chart-series-sources.pptx';
const source = name => readFileSync(join(test1, name));
const open = (name, bytes = source(name)) => createPptxDocumentSession(join(test1, name), bytes);
const slide = (ast, page) => ast.presentation.slides[page - 1];
const chart = (ast, page) => slide(ast, page).elements.findLast(shape => shape.type === 'chart');
const agentChart = (session, page) => session.preview({ view: 'pptx-agent-ast', selector: {
  scope: 'chart', slideId: slide(session.ast(), page).id, shapeId: chart(session.ast(), page).id,
} }).pptx.chart;
const on = (ast, page, kind, fields) => ({ kind: 'presentation.' + kind,
  slideId: slide(ast, page).id, shapeId: chart(ast, page).id, ...fields });
const batch = (...commands) => ({ kind: 'document.batch', commands });

function stage(name, command, select = ast => ast.chartDataEdits.at(-1)) {
  const { ast, entries } = parsePptxDocument(source(name));
  const state = { ast, sourceEntries: entries, revision: 0 };
  const result = applyPptxTransaction(state, command);
  assert.strictEqual(result.sourceEntries, state.sourceEntries);
  assert.strictEqual(result.ast.source, ast.source);
  return select(result.ast);
}

function changedParts(before, after) {
  const original = unzipSync(before), saved = unzipSync(after);
  return [...new Set([...Object.keys(original), ...Object.keys(saved)])].filter(part =>
    !original[part] || !saved[part] || Buffer.compare(original[part], saved[part]) !== 0).sort();
}

function checkChart(live, cold) {
  for (const key of ['title', 'chartType', 'partPath', 'bounds', 'sourceWorkbook', 'chartAppearance', 'canChangeChartType', 'axes', 'series']) {
    assert.deepEqual(cold[key], live[key], key + ' agrees across compiler and parser');
  }
}

async function savedCopy(name, session, tag, inspect) {
  const saved = session.save();
  const cold = open(name, saved);
  try {
    const validation = await cold.validateSchema({});
    assert.ok(validation.checkedParts >= 23);
    assert.equal(validation.invalidParts, 0, JSON.stringify(validation.issues));
    inspect(cold, saved);
  } finally { cold.close() }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, tag + '-native-reopened.pptx'), saved);
  return saved;
}

test('PPTX-E237 inserts, edits and duplicates an editable chart before any XML has been written', async () => {
  const name = insertionFixture;
  const session = open(name);
  const original = session.ast();
  const insert = { kind: 'presentation.addChart', slideId: slide(original, 1).id,
    title: 'Warehouse fit checks', chartType: 'bar', name: 'Fit checks',
    bounds: { x: 1500000, y: 1200000, width: 5400000, height: 3000000 },
    series: [{ name: 'Minutes', categories: ['Bay A', 'Bay B', 'Bay C'], values: [32, 27, 41] }] };
  try {
    const staged = stage(name, insert, ast => ast.shapeStructureEdits.at(-1));
    assert.equal(staged.kind, 'insertChart');
    assert.equal(staged.seed.series[0].values[0], 32);
    const insertion = session.apply(insert);
    assert.ok(insertion.changedParts.includes(staged.chartPart));
    assert.ok(insertion.changedParts.includes(staged.workbookPart));
    const live = chart(session.ast(), 1);
    assert.equal(live.partPath, staged.chartPart);
    assert.equal(live.sourceWorkbook.partPath, staged.workbookPart);
    assert.equal(live.editableData, true);
    assert.deepEqual(agentChart(session, 1).series.points.items.map(point => point.value), [32, 27, 41]);
    const edit = on(session.ast(), 1, 'setChartData', { series: [{ index: 0, values: [37, 27, 41] }] });
    const addSeries = on(session.ast(), 1, 'addChartSeries', {
      nameRange: live.series[0].nameFormula, sourceRange: live.series[0].valueFormula,
    });
    session.apply(batch(edit, addSeries));
    assert.deepEqual(chart(session.ast(), 1).series.map(series => series.values), [[37, 27, 41], [37, 27, 41]]);
    assert.strictEqual(session.ast().source, original.source);
    session.apply({ kind: 'presentation.duplicateSlide', slideId: insert.slideId, position: 1 });
    const copied = chart(session.ast(), 2);
    assert.notEqual(copied.sourceWorkbook.partPath, live.sourceWorkbook.partPath);
    assert.notEqual(copied.partPath, live.partPath);
    session.apply(on(session.ast(), 2, 'setChartData', { series: [{ index: 0, values: [70, 27, 41] }, { index: 1, values: [70, 27, 41] }] }));
    await savedCopy(name, session, 'pptx-07-e237', (cold, written) => {
      for (const page of [1, 2]) {
        const coldChart = chart(cold.ast(), page);
        checkChart(chart(session.ast(), page), coldChart);
        const packageEntries = unzipSync(written);
        const workbook = unzipSync(packageEntries[coldChart.sourceWorkbook.partPath]);
        assert.match(strFromU8(workbook['xl/worksheets/sheet1.xml']), new RegExp('<v>' + (page === 1 ? 37 : 70) + '</v>', 'u'));
      }
    });
  } finally { session.close() }
});

test('PPTX-E238 converts the selected plot and protects a newly authored line marker', async () => {
  const session = open(authoringFixture);
  try {
    const ast = session.ast();
    const old = chart(ast, 2);
    const convert = on(ast, 2, 'setChartType', { chartType: 'line' });
    assert.equal(stage(authoringFixture, convert).kind, 'chartPlotType');
    session.apply(convert);
    const live = chart(session.ast(), 2);
    assert.equal(live.chartType, 'line');
    assert.equal(live.chartAppearance.plot, 'line');
    assert.equal(agentChart(session, 2).type, 'line');
    assert.strictEqual(live.series, old.series);
    const saved = await savedCopy(authoringFixture, session, 'pptx-98-e238', cold => checkChart(live, chart(cold.ast(), 2)));
    assert.deepEqual(changedParts(source(authoringFixture), saved), [old.partPath]);
    session.apply(on(ast, 2, 'setChartMarker', { seriesIndex: 0, symbol: 'diamond', size: 7 }));
    const marked = session.ast();
    assert.equal(chart(marked, 2).canChangeChartType, false);
    assert.throws(() => session.apply({ ...convert, chartType: 'bar' }), /cannot be safely converted/u);
    assert.strictEqual(session.ast(), marked);
  } finally { session.close() }
});

const edits = [
  ['E240', 'chartLayout', 2, [['setChartLayout', { mode: 'compact' }]], item => assert.equal(item.chartAppearance.layout.width, .65)],
  ['E241', 'chartStyle', 2, [['setChartStyle', { style: 26 }]], item => assert.equal(item.chartAppearance.style, 26)],
  ['E242', 'chartAxisTitle', 2, [['setChartAxisTitle', { axis: 'category', text: 'Inspection batch' }]],
    item => assert.deepEqual(item.chartAppearance.axisTitles, { category: 'Inspection batch', value: 'Pressure (kPa)' })],
  ['E243-remove', 'chartLegend', 2, [['setChartLegend', { position: null }]], item => assert.equal(item.chartAppearance.legend, undefined)],
  ['E243-insert', 'chartLegend', 3, [['setChartLegend', { position: 'r' }]], item => assert.deepEqual(item.chartAppearance.legend, { position: 'r', overlay: false })],
  ['E244', 'chartLabels', 2, [
    ['setChartPointLabel', { seriesIndex: 0, pointIndex: 2, text: 'Witness check' }],
    ['setChartDataLabels', { position: 'outEnd', showValue: true, showSeries: true, showCategory: false, separator: '\n' }],
  ], item => {
    assert.equal(item.chartAppearance.labels.showSeries, true);
    assert.equal(item.chartAppearance.labels.separator, '\n');
    assert.deepEqual(item.chartAppearance.series[0].labels, {});
    assert.equal(item.chartAppearance.series[0].points[0].text, 'Witness check');
    assert.equal(item.chartAppearance.series[0].points[0].index, 2);
  }],
];

for (const [id, kind, page, changes, check] of edits) {
  test(`PPTX-${id} changes typed chart AST and writes just the selected chart part`, async () => {
    const session = open(authoringFixture);
    try {
      const old = session.ast();
      const commands = changes.map(([command, fields]) => on(old, page, command, fields));
      assert.equal(stage(authoringFixture, batch(...commands)).kind, kind);
      if (id === 'E242') {
        assert.throws(() => session.apply({ ...commands[0], axisId: '0' }), /axis was not found/u);
        assert.strictEqual(session.ast(), old);
      }
      session.apply(batch(...commands));
      const current = chart(session.ast(), page);
      assert.strictEqual(current.series, chart(old, page).series);
      check(current);
      const saved = await savedCopy(authoringFixture, session, 'pptx-98-' + id.toLowerCase(), cold => {
        checkChart(current, chart(cold.ast(), page));
        check(chart(cold.ast(), page));
      });
      assert.deepEqual(changedParts(source(authoringFixture), saved), [current.partPath]);
      if (id === 'E240') {
        session.apply(on(old, page, 'setChartLayout', { mode: 'automatic' }));
        assert.equal(chart(session.ast(), page).chartAppearance.layout, undefined);
        await savedCopy(authoringFixture, session, 'pptx-98-e240-reset', cold =>
          assert.equal(chart(cold.ast(), page).chartAppearance.layout, undefined));
      }
    } finally { session.close() }
  });
}
