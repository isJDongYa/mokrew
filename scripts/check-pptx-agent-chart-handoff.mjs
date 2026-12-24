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
// Run one native step on an external, read-only input. TABLE chooses the
// initiating route and REOPEN its return leg. The last incoming leg is read-only.
import assert from 'node:assert/strict';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';
import { installed } from './document-check.mjs';
import { changedParts, runHandoff } from './pptx-external-agent-roundtrip.mjs';
import { dualChart, dualReopen as reopen, dualTable as tableFirst, dualValues,
  inspectDualFiles, readDualHandoff } from './pptx-external-dual-chart.mjs';
import { inspectTimedParts, readTimedHandoff, timedCommand, timingCase } from './pptx-external-timed-handoff.mjs';

const [input, output] = process.argv.slice(2).map(path => resolve(path));
assert.ok(input && output && input !== output, 'Specify distinct input and output PPTX paths');
assert.ok(['P046', 'P052', 'P095'].includes(process.env.MOKREW_PPTX_EXTERNAL_CASE));
const { parseChartWorkbookAst } = await installed('document/dist/drawing/chartWorkbook.js');
const verify = reopen && !tableFirst;
const firstTable = tableFirst && !reopen;
const workbook = firstTable ? 'ppt/embeddings/fixture-chart-1.xlsx' : 'ppt/embeddings/Workbook1.xlsx';

async function inspectSingle(read, changed) {
  const { slide, shapes } = await read({ scope: 'slide', page: 4 });
  const charts = shapes.items.filter(item => item.type === 'chart');
  assert.equal(charts.length, 1);
  const target = { slideId: slide.slideId, shapeId: charts[0].shapeId };
  const series = [];
  const point = reopen || (!tableFirst && changed) ? 39 : 38;
  for (const [seriesIndex, values] of [[42, point, 50], [40, 35, 46]].entries()) {
    const selector = { scope: 'chart', ...target, seriesIndex };
    const { chart } = await read({ ...selector, pointIndex: 1 });
    assert.equal(chart.source.kind, 'embedded');
    assert.equal(chart.source.partPath, workbook);
    assert.equal(chart.pointSource.sheet, 'Chart Data');
    assert.equal(chart.pointSource.reference, seriesIndex ? 'C3' : 'B3');
    assert.equal(chart.pointSource.matchesCache, true);
    assert.equal(chart.pointSource.value, values[1]);
    assert.equal(chart.series.selectedPoint.value, values[1]);
    assert.equal(chart.series.selectedPoint.category, 'Outer Bay');
    const full = (await read(selector)).chart.series;
    assert.deepEqual(full.points.items.map(item => item.value), values);
    assert.equal(full.index, seriesIndex);
    series.push({ index: full.index, values });
  }
  const tableTarget = { slideId: (await read({ scope: 'slide', page: 3 })).slide.slideId,
    shapeId: '5', cellId: '5:cell:1:1' };
  const tables = [];
  const cell = tableFirst ? (reopen ? 43 : 42) + Number(changed) : 43;
  for (const [page, expected] of [[3, String(cell)], [7, '42']]) {
    const table = await read({ scope: 'table', page, shapeId: tableTarget.shapeId, cellId: tableTarget.cellId });
    assert.equal(table.cell.id, tableTarget.cellId);
    assert.equal(table.cell.text, expected);
    tables.push({ page, text: table.cell.text });
  }
  return { target, series, tableTarget, tables };
}

function edit(state) {
  if (timingCase) return timedCommand(state);
  if (dualChart && tableFirst && reopen) return { kind: 'presentation.formatTextRange',
    ...state.tableTarget, range: { start: 0, end: 2 }, style: { bold: true } };
  if (tableFirst) return { kind: 'presentation.setTableCellCharacters', ...state.tableTarget, replacements: [
    { paragraphIndex: 0, runIndex: 0, expected: reopen ? '43' : '42', text: dualChart || reopen ? '44' : '43' },
  ] };
  const chart = dualChart ? state.charts[0] : state;
  const series = structuredClone(chart.series);
  series[0].values[dualChart ? 0 : 1] = dualChart ? 45 : 39;
  return { kind: 'presentation.setChartData', ...chart.target, series };
}

let initial;
async function inspect(read, changed) {
  const state = timingCase ? await readTimedHandoff(read, changed)
    : dualChart ? await readDualHandoff(read, dualValues(changed)) : await inspectSingle(read, changed);
  initial ??= state;
  return state;
}

function packageCheck(source, saved, final) {
  const parts = changedParts(source, saved);
  const files = unzipSync(saved);
  for (const archive of [unzipSync(source), files]) {
    for (const [name, bytes] of Object.entries(archive)) if (name.endsWith('/')) assert.equal(bytes.length, 0);
  }
  if (verify) assert.deepEqual(saved, source);
  if (timingCase) {
    const from = inspectTimedParts(source, initial);
    const to = inspectTimedParts(saved, final, from);
    assert.deepEqual(to.changed, parts);
    return { parts, before: from.counts, after: to.counts, missingEffects: final.missingEffects };
  }
  let books;
  if (dualChart) {
    const before = inspectDualFiles(source, initial);
    const after = inspectDualFiles(saved, final, before);
    assert.deepEqual(after.changed, parts);
    books = after.books;
  } else {
    assert.deepEqual(parts, verify ? [] : tableFirst ? ['ppt/slides/slide3.xml'] : ['ppt/charts/chart1.xml', workbook]);
    books = [{ partPath: workbook, cells: { B2: 42, B3: firstTable ? 38 : 39, B4: 50, C2: 40, C3: 35, C4: 46 } }];
  }
  for (const { partPath, cells } of books) {
    const sheet = parseChartWorkbookAst(files[partPath]).sheets.find(item => item.name === 'Chart Data');
    for (const [ref, value] of Object.entries(cells)) assert.equal(sheet.cells[ref].value, value, partPath + '!' + ref);
  }
  return { parts, books };
}

await runHandoff(input, output, { command: verify ? undefined : edit, inspect, packageCheck,
  saveAs: !verify && process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1' });
