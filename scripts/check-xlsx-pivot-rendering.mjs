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

export const pivotRenderingFixture = 'xlsx-71-pivot-display-state.xlsx';
export function assertSavedPivotRendering(beforeBytes, afterBytes, columnOffset = 0) {
  const before = unzipSync(beforeBytes), after = unzipSync(afterBytes);
  for (const path of Object.keys(before).filter(path => /^xl\/(?:charts|pivotCache|pivotTables|slicers|slicerCaches|timelines|timelineCaches)\//u.test(path))) {
    assert.deepEqual(after[path], before[path], path);
  }
  const drawing = strFromU8(after['xl/drawings/drawing1.xml']);
  const from = drawing.match(/<xdr:from><xdr:col>(\d+)<\/xdr:col><xdr:colOff>(\d+)<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/u);
  assert.deepEqual(from?.slice(1).map(Number), [5, columnOffset, 3]);
  assert.match(drawing, /control:slicer name="DepartmentSelector"/u);
  assert.notDeepEqual(after['xl/drawings/drawing1.xml'], before['xl/drawings/drawing1.xml']);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-pivot-rendering');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path = join(fixtures, pivotRenderingFixture);
  const data = readFileSync(path);
  const source = open(path, data);
  const view = book => book.readWorkbookView({ view: 'workbench' }).workbook.sheets.find(sheet => sheet.name === 'Outline report');
  const before = view(source);
  const drawing = before.drawings.find(item => item.chart);
  source.apply({ kind: 'sheet.setDrawingAnchor', sheetId: before.id, drawingId: drawing.id,
    anchor: { kind: 'oneCell', from: { row: 4, column: 6 }, width: 435, height: 260 } });
  const bytes = source.save();
  const reopened = open(path, bytes);
  const outline = view(reopened);
  const chart = outline.drawings.find(item => item.chart);
  const nativeSheet = reopened.ast().worksheets.get(outline.id);
  const cell = ref => nativeSheet.cells.find(cell => cell.reference === ref);
  assertSavedPivotRendering(data, bytes);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, pivotRenderingFixture), bytes);

  test('XLSX-R051 keeps saved subtotal and grand-total bands bound to native displayed amounts', () => {
    assert.deepEqual(outline.pivotPresentation.rowTotals, [
      { kind: 'subtotal', index: 5, start: 2, end: 4 }, { kind: 'subtotal', index: 6, start: 2, end: 4 },
      { kind: 'grand', index: 8, start: 2, end: 4 },
    ]);
    assert.deepEqual(['D5', 'D6', 'D7', 'D8'].map(ref => cell(ref).content.value), [300, 450, 450, 750]);
  });

  test('XLSX-R052 decodes collapsed and expanded groups from the native pivot item details flag', () => {
    assert.deepEqual(outline.pivotPresentation.groups, [{ row: 5, column: 2, collapsed: true }, { row: 6, column: 2, collapsed: false }]);
    assert.deepEqual(outline.pivotPresentation, before.pivotPresentation);
    assert.equal(cell('C5')?.content?.value, undefined);
    assert.equal(cell('C7').content.value.text, 'February');
    const report = reopened.ast().workbook.advancedData.pivotTables.find(item => item.name === 'ShipmentOutline');
    assert.deepEqual(report.fields[0].items.map(item => item.detailsHidden), [true, false]);
  });

  test('XLSX-R053 reads and preserves the anchored slicer and its exact saved choices', () => {
    const slicer = outline.drawings.find(item => item.slicer);
    assert.equal(slicer.kind, 'slicer');
    assert.equal(slicer.anchor.from.column, 2);
    assert.equal(slicer.anchor.from.row, 10);
    assert.equal(slicer.slicer.caption, 'Department selector');
    assert.deepEqual(slicer.slicer.items.map(item => [item.value, item.selected]), [['North', false], ['East', true]]);
    assert.deepEqual(slicer.slicer, before.drawings.find(item => item.slicer).slicer);
  });

  test('XLSX-R057 writes a new native cell anchor without disturbing the chart and controls', () => {
    assert.deepEqual([drawing.anchor.from.column, drawing.anchor.from.row], [5, 3]);
    assert.deepEqual(chart.anchor, { kind: 'oneCell', from: { row: 4, column: 6, rowOffset: 0, columnOffset: 0 }, width: 435, height: 260 });
  });

  test('XLSX-R058 paints the saved series fallback when the source cells have no values', () => {
    assert.ok(['D21', 'D22', 'E21', 'E22'].every(ref => !cell(ref)));
    const series = chart.chart.plots[0].series[0];
    assert.deepEqual(series.categories, ['East', 'North']);
    assert.deepEqual(series.values, [300, 450]);
  });
}
