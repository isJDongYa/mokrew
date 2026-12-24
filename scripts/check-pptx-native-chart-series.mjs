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
import { installed, tree } from './document-check.mjs';
import { checkEmbeddedCells, hasWorkbookEditor } from './pptx-checks/support/chart-sources.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-native-chart-series');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(runtime, 'session.js')));
const { parsePptxDocument } = await import(pathToFileURL(join(runtime, 'parser/document.js')));
const { applyPptxTransaction } = await import(pathToFileURL(join(runtime, 'editor/transaction.js')));
const original = 'pptx-07-tables-and-charts.pptx';
const sourceRanges = 'regressions/pptx-98-native-chart-series-sources.pptx';
const sourceSeries = sourceRanges;
const valuesRange = "'Review Data'!$D$2:$D$4";
const nameRange = "'Review Data'!$D$1";
const correction = [46, 47, 58];
const live = session => session.ast().presentation;
const chartOn = (deck, position = 1) => deck.slides[position].elements.find(shape => shape.type === 'chart');
const bytes = name => readFileSync(join(fixtures, name));
const open = (name, input = bytes(name)) => createPptxDocumentSession(name, input);
const set = (deck, kind, change) => ({
  kind: 'presentation.' + kind, slideId: deck.slides[1].id, shapeId: chartOn(deck).id, ...change,
});
const chartQuery = (session, options = {}) => session.preview({ view: 'pptx-agent-ast', selector: {
  scope: 'chart', slideId: live(session).slides[1].id, shapeId: chartOn(live(session)).id, ...options,
} });

function changedParts(before, after) {
  const source = unzipSync(before), saved = unzipSync(after);
  return [...new Set([...Object.keys(source), ...Object.keys(saved)])].filter(part =>
    !source[part] || !saved[part] || Buffer.compare(source[part], saved[part]) !== 0).sort();
}

async function verifySaved(name, saved, alias, inspect) {
  const cold = open(name, saved);
  try {
    inspect(cold);
    const schema = await cold.validateSchema({});
    assert.ok(schema.checkedParts > 0, JSON.stringify(schema));
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  } finally { cold.close() }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, alias), saved);
}

test('PPTX-P183/P184/P185 reads native formulas, ordered typed caches, and an actual embedded editable workbook', async t => {
  const session = open(original);
  try {
    const chart = chartOn(live(session));
    const [first, second] = chart.series;
    const native = chartQuery(session, { limit: 2 }).pptx.chart;
    assert.deepEqual([first.nameFormula, first.categoryFormula, first.valueFormula],
      ["'Chart Data'!$B$1", "'Chart Data'!$A$2:$A$4", "'Chart Data'!$B$2:$B$4"]);
    assert.deepEqual(chart.sourceWorkbook, { kind: 'embedded', relationshipId: 'rId1', partPath: 'ppt/embeddings/fixture-chart-1.xlsx' });
    assert.deepEqual(native.source, chart.sourceWorkbook);
    assert.deepEqual([first.sources.values.kind, first.sources.values.cache.kind, first.sources.values.cache.count], ['numRef', 'numCache', 3]);
    assert.deepEqual(first.sources.categories.cache.levels[0].map(point => point.value), ['North Pier', 'Outer Bay', 'Tide Beacon']);
    assert.deepEqual(first.sources.values.cache.levels[0], [{ index: 0, value: '42' }, { index: 1, value: '38' }, { index: 2, value: '50' }]);
    assert.deepEqual(native.series.sources.values.cache.points.items, [{ index: 0, text: '42' }, { index: 1, text: '38' }]);
    assert.equal(chartQuery(session, { snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 2 }).pptx.chart.series.sources.values.cache.points.items[0].text, '50');
    assert.deepEqual(second.values, [40, 35, 46]);
    const embedded = session.readPart(chart.sourceWorkbook.partPath);
    await checkEmbeddedCells(embedded, 'Chart Data', { A2:'North Pier', B2:42, B3:38, B4:50, C2:40, C3:35, C4:46 });
    await t.test('XLSX preview and schema agree with the embedded workbook', { skip: !hasWorkbookEditor(tree) }, async () => {
      const { createXlsxDocumentSession } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
      const nested = createXlsxDocumentSession('Chart Data.xlsx', embedded);
      try {
        const sheet = nested.ast().preview.workbook.sheets[0];
        assert.equal(sheet.name, 'Chart Data');
        for (const [ref, value] of [['A2', 'North Pier'], ['B2', '42'], ['B3', '38'], ['B4', '50']]) {
          assert.equal(String(sheet.rows.flatMap(row => row.cells).find(cell => cell.ref === ref)?.value), value);
        }
        const schema = await nested.validateSchema({});
        assert.ok(schema.checkedParts > 0);
        assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
      } finally { nested.close() }
    });
  } finally { session.close() }
});

test('PPTX-E239 projects the replaced series cache before save, retains source identity, and compiles only the selected chart', async () => {
  const input = bytes(sourceRanges);
  const { ast, entries } = parsePptxDocument(input);
  const baseline = chartOn(ast.presentation);
  const initial = { ast, sourceEntries: entries, revision: 0 };
  const command = set(ast.presentation, 'setChartSeriesSource', { seriesIndex: 0, sourceRange: valuesRange });
  const staged = applyPptxTransaction(initial, command);
  assert.strictEqual(staged.sourceEntries, entries);
  assert.strictEqual(staged.ast.source, ast.source);
  assert.deepEqual(staged.result.changedParts, [baseline.partPath]);
  assert.deepEqual(staged.ast.chartDataEdits.map(edit => edit.kind), ['chartSeriesSource']);
  const session = open(sourceRanges);
  try {
    const originalSchema = await session.validateSchema({});
    assert.deepEqual([originalSchema.checkedParts, originalSchema.invalidParts], [28, 0]);
    const before = session.ast();
    assert.equal(session.apply({ ...command, sourceRange: baseline.series[0].valueFormula }).changed, false);
    for (const sourceRange of ["'Review Data'!$D$2:$D$3", "'Review Data'!$E$2:$E$4", "'[Elsewhere.xlsx]Review Data'!$D$2:$D$4"]) {
      assert.throws(() => session.apply({ ...command, sourceRange }));
      assert.strictEqual(session.ast(), before);
    }
    const result = session.apply(command);
    const current = session.ast();
    assert.ok(result.changed);
    const working = chartOn(current.presentation);
    assert.deepEqual(working.series[0].values, correction);
    assert.strictEqual(working.series[1], chartOn(before.presentation).series[1]);
    assert.deepEqual(chartQuery(session).pptx.chart.series.points.items.map(point => point.value), correction);
    assert.equal(chartQuery(session).pptx.chart.series.sources.values.formula, valuesRange);
    assert.equal(session.undo(), true);
    assert.strictEqual(session.ast(), before);
    assert.equal(session.redo(), true);
    assert.strictEqual(session.ast(), current);
    const saved = session.save();
    assert.deepEqual(changedParts(input, saved), [baseline.partPath]);
    await verifySaved(sourceRanges, saved, 'pptx-98-native-series-source-reopened.pptx', cold => {
      assert.deepEqual(chartOn(live(cold)).series, working.series);
      assert.deepEqual(chartOn(live(cold)).sourceWorkbook, baseline.sourceWorkbook);
    });
  } finally { session.close() }
});

test('PPTX-E239 reads preceding native workbook updates and preserves the copied slide at the point of copying', async () => {
  const session = open(sourceRanges);
  try {
    const before = live(session);
    const first = chartOn(before).series[0];
    const updateCells = set(before, 'setChartData', { series: [
      { index: 0, values: [112, 113, 114] }, { index: 1, name: chartOn(before).series[1].name },
    ] });
    const retarget = set(before, 'setChartSeriesSource', { seriesIndex: 1, sourceRange: first.valueFormula });
    session.apply({ kind: 'document.batch', commands: [updateCells, retarget] });
    assert.deepEqual(chartOn(live(session)).series[1].values, [112, 113, 114]);
    session.apply({ kind: 'presentation.duplicateSlide', slideId: before.slides[1].id, position: 2 });
    session.apply({ ...retarget, sourceRange: valuesRange });
    const state = live(session);
    assert.deepEqual(chartOn(state).series[1].values, correction);
    assert.deepEqual(chartOn(state, 2).series[1].values, [112, 113, 114]);
    await verifySaved(sourceRanges, session.save(), 'pptx-98-native-series-source-and-copy-reopened.pptx', cold => {
      const original = chartOn(live(cold)), copy = chartOn(live(cold), 2);
      assert.notEqual(copy.partPath, original.partPath);
      assert.notEqual(copy.sourceWorkbook.partPath, original.sourceWorkbook.partPath);
      assert.deepEqual(original.series, chartOn(state).series);
      assert.deepEqual(copy.series, chartOn(state, 2).series);
    });
  } finally { session.close() }
});

test('PPTX-E239 rejects an ambiguous shared chart part without publishing staged changes', () => {
  const entries = unzipSync(bytes(sourceRanges));
  const rels = 'ppt/slides/_rels/slide3.xml.rels';
  entries[rels] = Buffer.from(Buffer.from(entries[rels]).toString().replace('../charts/chart2.xml', '../charts/chart1.xml'));
  const session = open(sourceRanges, zipSync(entries));
  try {
    const before = session.ast();
    assert.throws(() => session.apply(set(before.presentation, 'setChartSeriesSource',
      { seriesIndex: 0, sourceRange: valuesRange })), /shares its native part/u);
    assert.strictEqual(session.ast(), before);
    assert.equal(session.state().dirty, false);
  } finally { session.close() }
});

test('PPTX-E264 appends a typed workbook series with a stable index, then compiles only its chart part', async () => {
  const input = bytes(sourceSeries);
  const { ast, entries } = parsePptxDocument(input);
  const baseline = chartOn(ast.presentation);
  const add = set(ast.presentation, 'addChartSeries', { nameRange, sourceRange: valuesRange });
  const staged = applyPptxTransaction({ ast, sourceEntries: entries, revision: 0 }, add);
  assert.strictEqual(staged.sourceEntries, entries);
  assert.strictEqual(staged.ast.source, ast.source);
  assert.deepEqual(staged.result.changedParts, [baseline.partPath]);
  const session = open(sourceSeries);
  try {
    assert.throws(() => session.apply({ ...add, nameRange: "'Review Data'!$D$2" }), /saved text name/u);
    session.apply(add);
    const chart = chartOn(live(session));
    const [first, second, inserted] = chart.series;
    assert.deepEqual([first, second], baseline.series);
    assert.deepEqual([inserted.index, inserted.order, inserted.name, inserted.values], [2, 2, 'Corrected', correction]);
    assert.deepEqual(inserted.sources.categories, first.sources.categories);
    assert.equal(chartQuery(session, { seriesIndex: 2 }).pptx.chart.series.sources.values.formula, valuesRange);
    const saved = session.save();
    assert.deepEqual(changedParts(input, saved), [baseline.partPath]);
    await verifySaved(sourceSeries, saved, 'pptx-98-native-series-insertion-reopened.pptx', cold => {
      assert.deepEqual(chartOn(live(cold)).series, chart.series);
    });
  } finally { session.close() }
});
