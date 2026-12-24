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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { strFromU8, unzipSync, zipSync } from 'fflate';

const test1 = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-native-chart-appearance');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(runtime, 'session.js')));
const { parsePptxDocument } = await import(pathToFileURL(join(runtime, 'parser/document.js')));
const { applyPptxTransaction } = await import(pathToFileURL(join(runtime, 'editor/transaction.js')));
const fixture = join(test1, 'regressions/pptx-98-native-chart-series-sources.pptx');
const bytes = readFileSync(fixture);
const open = (data = bytes) => createPptxDocumentSession(fixture, data);
const chart = (deck, page) => deck.slides[page - 1].elements.find(shape => shape.type === 'chart');
const deck = session => session.ast().presentation;
const on = (current, page, kind, fields) => ({
  kind: 'presentation.' + kind, slideId: current.slides[page - 1].id, shapeId: chart(current, page).id, ...fields,
});
const report = (session, page, seriesIndex = 0) => {
  const target = deck(session).slides[page - 1];
  const { id: shapeId } = chart(deck(session), page);
  return session.preview({ view: 'pptx-agent-ast', selector: {
    scope: 'chart', slideId: target.id, shapeId, seriesIndex, limit: 1,
  } }).pptx.chart;
};
const archive = bytes => unzipSync(bytes);
const text = (bytes, part) => strFromU8(archive(bytes)[part]);
const axis = (current, type = 'value') => current.axes.find(axis => axis.type === type);
const addLineSeries = current => {
  const line = chart(current, 3).series[0];
  return on(current, 3, 'addChartSeries', { nameRange: line.nameFormula, sourceRange: line.valueFormula });
};

function changedParts(before, after) {
  const source = archive(before), saved = archive(after);
  return [...new Set([...Object.keys(source), ...Object.keys(saved)])].filter(part =>
    !source[part] || !saved[part] || Buffer.compare(source[part], saved[part]) !== 0).sort();
}

function prep(kind, page, fields) {
  const { ast, entries } = parsePptxDocument(bytes);
  const baseline = { ast, sourceEntries: entries, revision: 0 };
  const command = on(ast.presentation, page, kind, fields);
  return { baseline, command, source: chart(ast.presentation, page) };
}

function verifyStage(baseline, command, part, editKind) {
  const candidate = applyPptxTransaction(baseline, command);
  assert.strictEqual(candidate.sourceEntries, baseline.sourceEntries);
  assert.strictEqual(candidate.ast.source, baseline.ast.source);
  assert.deepEqual(candidate.result.changedParts, [part]);
  assert.equal(candidate.ast.chartDataEdits.at(-1).kind, editKind);
  return candidate.ast.chartDataEdits.at(-1);
}

async function saveAndReopen(session, page, alias, before = bytes, exact = true) {
  const target = chart(deck(session), page);
  const saved = session.save();
  if (exact) assert.deepEqual(changedParts(before, saved), [target.partPath]);
  const reopened = open(saved);
  try {
    const cold = chart(deck(reopened), page);
    assert.deepEqual(cold.chartAppearance, target.chartAppearance);
    assert.deepEqual(cold.axes, target.axes);
    assert.deepEqual(cold.series, target.series);
    if (exact) assert.deepEqual(cold.sourceWorkbook, target.sourceWorkbook);
    else assert.equal(cold.sourceWorkbook.kind, target.sourceWorkbook.kind);
    const validation = await reopened.validateSchema({});
    assert.ok(validation.checkedParts >= 28);
    assert.equal(validation.invalidParts, 0, JSON.stringify(validation.issues));
  } finally { reopened.close() }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, `pptx-98-${alias}-native-reopened.pptx`), saved);
  return saved;
}

test('PPTX-E265 changes only the chosen native line-series marker and handles a pending series insertion', async () => {
  const { baseline, source } = prep('setChartMarker', 3, { seriesIndex: 1, symbol: 'triangle', size: 9 });
  const add = addLineSeries(baseline.ast.presentation);
  const change = on(baseline.ast.presentation, 3, 'setChartMarker', { seriesIndex: 1, symbol: 'triangle', size: 9 });
  const edit = verifyStage(baseline, { kind: 'document.batch', commands: [add, change] }, source.partPath, 'chartSeriesMarker');
  assert.deepEqual(edit.marker, { symbol: 'triangle', size: 9 });
  assert.equal(edit.seriesIndex, 1);
  const session = open();
  try {
    assert.throws(() => session.apply(change), /series was not found/u);
    const original = session.ast();
    assert.throws(() => session.apply({ kind: 'document.batch', commands: [add, { ...change, size: 73 }] }), /Invalid PPTX series marker/u);
    assert.strictEqual(session.ast(), original);
    session.apply({ kind: 'document.batch', commands: [add, change] });
    assert.equal(session.apply(change).changed, false);
    const current = chart(deck(session), 3);
    assert.deepEqual(current.chartAppearance.series.map(item => item.marker), [{ symbol: 'circle', size: 5 }, { symbol: 'triangle', size: 9 }]);
    assert.deepEqual(report(session, 3, 0).series.marker, { symbol: 'circle', size: 5 });
    assert.deepEqual(report(session, 3, 1).series.marker, { symbol: 'triangle', size: 9 });
    assert.equal(session.undo(), true);
    assert.strictEqual(session.ast(), original);
    assert.equal(session.redo(), true);
    const result = await saveAndReopen(session, 3, 'marker');
    const xml = text(result, source.partPath);
    const series = [...xml.matchAll(/<c:ser>(.*?)<\/c:ser>/gsu)].map(match => match[1]);
    assert.match(series[0], /<c:symbol val="circle"/u);
    assert.match(series[1], /<c:symbol val="triangle"\s*\/><c:size val="9"/u);
  } finally { session.close() }
});

test('PPTX-E266 updates the identified value axis and leaves the category axis and workbook alone', async () => {
  const { baseline, source, command } = prep('setChartLogScale', 3, { base: 10, axisId: '2140495176' });
  assert.equal(source.chartAppearance.valueAxisId, axis(source).id);
  const edit = verifyStage(baseline, command, source.partPath, 'chartValueScale');
  assert.equal(edit.axisId, axis(source).id);
  const session = open();
  try {
    const original = session.ast();
    for (const invalid of [{ ...command, axisId: axis(source, 'category').id }, { ...command, base: 1 },
      on(deck(session), 2, 'setChartLogScale', { base: 10 })]) assert.throws(() => session.apply(invalid), /axis|base|positive/u);
    assert.strictEqual(session.ast(), original);
    session.apply(command);
    assert.equal(session.apply(command).changed, false);
    const edited = chart(deck(session), 3);
    assert.deepEqual(axis(edited, 'category'), axis(source, 'category'));
    assert.deepEqual(axis(edited), { ...axis(source), logBase: 10 });
    assert.equal(report(session, 3).appearance.valueAxisId, axis(source).id);
    assert.equal(report(session, 3).appearance.scale.logBase, 10);
    const result = await saveAndReopen(session, 3, 'log-axis');
    assert.match(text(result, source.partPath), /<c:valAx>.*?<c:scaling><c:logBase val="10"/su);
    session.apply({ ...command, base: null });
    assert.deepEqual(axis(chart(deck(session), 3)), axis(source));
    assert.equal(report(session, 3).appearance.scale.logBase, undefined);
    const linear = open(session.save());
    try { assert.deepEqual(chart(deck(linear), 3).chartAppearance.scale, source.chartAppearance.scale) }
    finally { linear.close() }
  } finally { session.close() }
});

test('PPTX-E267 turns auxiliary value gridlines on and off without changing either axis or the minor interval', async () => {
  for (const [page, visible] of [[2, true], [3, false]]) {
    const { baseline, source, command } = prep('setChartMinorGridlines', page, { visible });
    const edit = verifyStage(baseline, command, source.partPath, 'chartMinorGridlines');
    assert.equal(edit.axisId, axis(source).id);
    const session = open();
    try {
      assert.throws(() => session.apply({ ...command, axisId: axis(source, 'category').id }), /value axis was not found/u);
      assert.throws(() => session.apply({ ...command, visible: 'true' }), /whether to show/u);
      session.apply(command);
      assert.equal(session.apply(command).changed, false);
      const live = chart(deck(session), page);
      assert.deepEqual(live.axes, source.axes);
      assert.equal(report(session, page).appearance.scale.minorStep, source.chartAppearance.scale.minorStep);
      assert.deepEqual(report(session, page).appearance.minorGridlines,
        visible ? { color: '839B9F', dash: 'sysDot', hidden: false } : undefined);
      const saved = await saveAndReopen(session, page, visible ? 'minor-grid-visible' : 'minor-grid-removed');
      const xml = text(saved, source.partPath);
      assert.equal(/<c:minorGridlines[\s>]/u.test(xml), visible);
      assert.match(xml, new RegExp(`<c:minorUnit val="${source.chartAppearance.scale.minorStep}"`, 'u'));
    } finally { session.close() }
  }
});

test('PPTX-E267 shows an authored no-fill gridline while retaining its dash and scale', async () => {
  const entries = archive(bytes);
  const part = 'ppt/charts/chart2.xml';
  const original = strFromU8(entries[part]);
  const signature = /(<c:minorGridlines>.*?<a:ln[^>]*>)(<a:solidFill>.*?<\/a:solidFill>)/su;
  assert.match(original, signature);
  entries[part] = Buffer.from(original.replace(signature, '$1<a:noFill/>'));
  const altered = zipSync(entries);
  const session = open(altered);
  try {
    const old = chart(deck(session), 3);
    assert.deepEqual(old.chartAppearance.minorGridlines, { dash: 'sysDot', hidden: true });
    session.apply(on(deck(session), 3, 'setChartMinorGridlines', { visible: true }));
    assert.deepEqual(report(session, 3).appearance.minorGridlines, { dash: 'sysDot', hidden: false });
    await saveAndReopen(session, 3, 'minor-grid-restored', altered);
  } finally { session.close() }
});

test('PPTX-E268 shows the native data table with partial flag edits, then removes the table cleanly', async () => {
  const { baseline, source, command } = prep('setChartDataTable', 2, { visible: true, keys: false });
  const edit = verifyStage(baseline, command, source.partPath, 'chartDataTable');
  assert.deepEqual(edit.flags, { horizontal: true, vertical: true, outline: true, keys: false });
  const session = open();
  try {
    assert.throws(() => session.apply({ ...command, keys: 'true' }), /flags/u);
    session.apply(command);
    assert.equal(session.apply(command).changed, false);
    session.apply({ ...command, keys: undefined, vertical: false });
    assert.deepEqual(report(session, 2).appearance.dataTable, { horizontal: true, vertical: false, outline: true, keys: false });
    const saved = await saveAndReopen(session, 2, 'data-table');
    assert.match(text(saved, source.partPath),
      /<c:dTable><c:showHorzBorder val="1"\s*\/><c:showVertBorder val="0"\s*\/><c:showOutline val="1"\s*\/><c:showKeys val="0"/u);
    session.apply({ ...command, visible: false });
    assert.equal(report(session, 2).appearance.dataTable, undefined);
    const hidden = await saveAndReopen(session,2,'data-table-hidden',saved);
    assert.doesNotMatch(text(hidden, source.partPath), /<c:dTable/u);
    const cold = open(hidden);
    try {
      const values = {horizontal:true,vertical:false,outline:true,keys:false};
      assert.deepEqual(chart(deck(cold),2).chartAppearance.hiddenDataTable,values);
      cold.apply(on(deck(cold),2,'setChartDataTable',{visible:true}));
      assert.deepEqual(report(cold,2).appearance.dataTable,values);
      const restored = await saveAndReopen(cold,2,'data-table-restored',hidden);
      assert.doesNotMatch(text(restored, source.partPath), /hiddenTable/u);
    } finally { cold.close() }
  } finally { session.close() }
});

test('Native chart journal preserves the copy-time appearance while later chart edits remain independent', async () => {
  const session = open();
  try {
    const starting = deck(session);
    const marker = on(starting, 3, 'setChartMarker', { seriesIndex: 0, symbol: 'diamond', size: 8 });
    const scale = on(starting, 3, 'setChartLogScale', { base: 10 });
    const grid = on(starting, 3, 'setChartMinorGridlines', { visible: false });
    const table = on(starting, 3, 'setChartDataTable', { visible: true, horizontal: false });
    session.apply({ kind: 'document.batch', commands: [marker, scale, grid, table] });
    session.apply({ kind: 'presentation.duplicateSlide', slideId: marker.slideId, position: 3 });
    const copy = chart(deck(session), 4);
    session.apply({ ...marker, symbol: 'triangle' });
    session.apply({ ...scale, base: null });
    const saved = await saveAndReopen(session, 4, 'chart-appearance-before-copy', bytes, false);
    const reopened = open(saved);
    try {
      const original = chart(deck(reopened), 3), duplicate = chart(deck(reopened), 4);
      assert.notEqual(original.partPath, duplicate.partPath);
      assert.notEqual(original.sourceWorkbook.partPath, duplicate.sourceWorkbook.partPath);
      assert.equal(original.chartAppearance.series[0].marker.symbol, 'triangle');
      assert.equal(original.chartAppearance.scale.logBase, undefined);
      assert.equal(duplicate.chartAppearance.series[0].marker.symbol, 'diamond');
      assert.equal(duplicate.chartAppearance.scale.logBase, 10);
      assert.deepEqual(duplicate.chartAppearance, copy.chartAppearance);
    } finally { reopened.close() }
  } finally { session.close() }
  assert.deepEqual(readFileSync(fixture), bytes);
});

test('PPTX-091 and PPTX-092 preserve native layouts and the workbook reference of a filtered series', async () => {
  const session = open();
  try {
    const target = chart(deck(session), 2);
    const seriesIndex = target.series[0].index;
    const seriesIndexVisible = target.series[1].index;
    const command = (kind, fields) => on(deck(session), 2, kind, fields);
    const titlePosition = { x: .36, y: .12 };
    const legendPosition = { x: .34, y: .64 };
    const labelPosition = { x: .18, y: .31 };
    const filter = fields => command('setChartSeriesFilter', fields);
    assert.throws(() => session.apply(filter({ hiddenSeries: [seriesIndex, seriesIndexVisible] })), /one valid series/u);
    session.apply(command('setChartElementPosition', { element: { kind: 'title' }, position: titlePosition }));
    session.apply(command('setChartElementPosition', { element: { kind: 'legend' }, position: legendPosition }));
    session.apply(command('setChartPointLabel', { seriesIndex, pointIndex: 0, text: 'Repositioned point' }));
    session.apply(command('setChartElementPosition', { element: { kind: 'label', seriesIndex, pointIndex: 0 }, position: labelPosition }));
    session.apply(filter({ hiddenSeries: [seriesIndex] }));
    const saved = session.save();
    assert.deepEqual(changedParts(bytes, saved), [target.partPath]);
    const filtered = open(saved);
    try {
      const current = chart(deck(filtered), 2);
      const layout = (pos) => ({ xMode: 'edge', yMode: 'edge', ...pos });
      assert.deepEqual(current.chartAppearance.titleLayout, layout(titlePosition));
      assert.deepEqual(current.chartAppearance.legend.layout, layout(legendPosition));
      assert.deepEqual(current.chartAppearance.series[0].points[0].layout, layout(labelPosition));
      assert.deepEqual(current.chartAppearance.hiddenSeries, [seriesIndex]);
      assert.deepEqual(current.series, target.series);
      const validation = await filtered.validateSchema({});
      assert.equal(validation.invalidParts, 0, JSON.stringify(validation.issues));
      const values = [...current.series[0].values];
      values[0] += 1;
      filtered.apply(on(deck(filtered), 2, 'setChartData', { series: [
        { index: seriesIndex, values }, { index: seriesIndexVisible, values: current.series[1].values },
      ] }));
      const edited = open(filtered.save());
      try {
        const updated = chart(deck(edited), 2);
        assert.deepEqual(updated.series[0].values, values);
        assert.equal(updated.series[0].valueFormula, target.series[0].valueFormula);
        edited.apply(on(deck(edited), 2, 'setChartSeriesFilter', { hiddenSeries: [] }));
        const restored = edited.save();
        assert.doesNotMatch(text(restored, target.partPath), /filteredBarSeries/u);
        const final = open(restored);
        try {
          assert.deepEqual(chart(deck(final), 2).series[0].values, values);
          const report = await final.validateSchema({});
          assert.equal(report.invalidParts, 0, JSON.stringify(report.issues));
          mkdirSync(output, { recursive: true });
          writeFileSync(join(output, 'pptx-98-filtered-chart-reopened.pptx'), saved);
          writeFileSync(join(output, 'pptx-98-restored-chart-and-workbook.pptx'), restored);
          writeFileSync(join(output, 'chart-layout-filter-schema.json'), JSON.stringify({ filtered: validation, restored: report }, null, 2));
        } finally { final.close() }
      } finally { edited.close() }
    } finally { filtered.close() }
  } finally { session.close() }
});
