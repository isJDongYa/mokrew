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
import { test } from 'node:test';
import { xlsxPart, createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const { NumericSum } = await xlsxPart('ast/accumulator.js');
const sheetId = 'workbook:sheet:1';
const change = (kind, options) => ({ kind: 'sheet.' + kind, sheetId, ...options });
const set = (cell, value) => ({ kind: 'sheet.setCell', sheet: sheetId, cell, value });
const formula = (cell, text) => ({ ...set(cell, null), formula: { kind: 'normal', text } });
const read = (s, cell) => s.readWorkbookView({ view: 'xlsx-agent-ast', selector: { scope: 'cell', sheetId, cell } }).xlsx.cell;
const summary = (s, ranges, options = {}) => s.readWorkbookView({ view: 'selection-summary', sheet: sheetId, ranges, ...options });
const run = (s, ...commands) => s.apply({ kind: 'document.batch', commands });
const reopen = (s, options = {}) => open('summary.xlsx', s.serialize(), options);
function mixed() {
  const s = blank();
  run(s, set('A1', 10), set('A2', '007'), set('A3', 7), set('A5', 3), formula('C2', '1/0'), set('C1', 20), set('C3', 5), set('B1', 999));
  s.apply(change('setRowProperties', { row: 3, hidden: true }));
  s.apply(change('setColumnProperties', { min: 3, max: 3, hidden: true }));
  return s;
}

test('C-075 overlapping summaries count each selected cell once in standard, deferred and paged views', () => {
  const first = mixed(), ranges = ['A1:A5', 'C1:C4', 'A3:A6'];
  for (const s of [first, reopen(first, { preview: false }), reopen(first, { paged: true, preview: false })]) {
    const original = s.ast();
    for (const visibleOnly of [false, true]) {
      const { count, numeric, sum, average } = summary(s, ranges, { visibleOnly });
      assert.deepEqual([count, numeric, sum, average], visibleOnly ? [3, 2, 13, 6.5] : [7, 5, 45, 9]);
      let page, n = 0, total = 0, present = 0;
      do {
        page = summary(s, ranges, { visibleOnly, windowed: true, windowRows: 1, nextRow: page?.nextRow, expected: page?.expected });
        total += page.sum; n += page.numeric; present += page.count;
      } while (page.nextRow);
      assert.deepEqual([present, n, total], [count, numeric, sum]);
    }
    assert.equal(s.ast(), original);
  }
});

test('C-075 plan disjoint totals, preserve gap, propagate errors, recalculate and round trip', () => {
  const s = mixed(), ranges = ['A1:A5', 'C1:C4'];
  const before = s.ast();
  const { plan } = s.readWorkbookView({ view: 'auto-sum-plan', sheet: sheetId, ranges });
  assert.deepEqual(plan, [{ cell: 'A6', formula: 'SUM(A1:A5)' }, { cell: 'C4', formula: 'SUM(C1:C3)' }]);
  assert.equal(s.ast(), before);
  s.apply(change('autoSumSelection', { ranges }));
  for (const { cell, formula } of plan) assert.equal(read(s, cell).formula.text, formula);
  assert.equal(read(s, 'A6').value, 20);
  assert.equal(read(s, 'C4').value, '#DIV/0!');
  assert.equal(read(s, 'B1').value, 999);
  run(s, set('C2', 3), set('A3', 12));
  assert.equal(read(s, 'A6').value, 25);
  assert.equal(read(s, 'C4').value, 28);
  const saved = reopen(s);
  assert.equal(read(saved, 'A6').value, 25);
  assert.equal(read(saved, 'C4').value, 28);
  assert.equal(summary(saved, ['A1:A5', 'C1:C3']).sum, 53);
  s.undo(); s.undo();
  assert.equal(read(s, 'A6').present, false);
  assert.equal(read(s, 'C4').present, false);
});

test('C-075 overlapping selections or occupied outputs never commit partial totals', () => {
  const s = mixed();
  s.apply(set('C4', 'reserved'));
  const initial = s.ast();
  for (const ranges of [['A1:A5', 'C1:C3'], ['A1:A5', 'A3:A6'], ['A1:A5', 'A6:A8'], ['A1:A5', 'D1']]) {
    assert.throws(() => s.apply(change('autoSumSelection', { ranges })), /覆盖|重叠|冲突|明确/);
    assert.equal(s.ast(), initial);
  }
  s.apply(change('autoSumSelection', { range: 'A1:A5' }));
  assert.equal(read(s, 'A6').value, 20);
});

test('C-077 raw equality and stable numeric sort remain distinct from rendered equality', () => {
  const s = blank();
  run(s, set('A1', 1.004), set('A2', 1.003), set('A3', 1.004), set('B1', 'first'), set('B2', 'small'), set('B3', 'second'),
    formula('D1', 'A1=A2'), formula('D2', 'A1=A3'), formula('D3', 'A1>A2'), formula('D4', 'SUM(A1:A3)'));
  s.apply(change('setRangeStyle', { range: 'A1:A3', style: { numberFormat: '0.00' } }));
  assert.deepEqual(['A1', 'A2', 'A3'].map(c => read(s, c).formattedValue), ['1.00', '1.00', '1.00']);
  assert.deepEqual(['D1', 'D2', 'D3'].map(c => read(s, c).value), [false, true, true]);
  assert.equal(summary(s, ['A1:A3']).sum, read(s, 'D4').value);
  s.apply(change('sortRange', { range: 'A1:B3', keys: [{ column: 1, order: 'ascending' }] }));
  const post = reopen(s);
  assert.deepEqual(['B1', 'B2', 'B3'].map(c => read(post, c).value), ['small', 'first', 'second']);
  assert.deepEqual(['A1', 'A2', 'A3'].map(c => read(post, c).value), [1.003, 1.004, 1.004]);
});

test('C-077 cancellation and partial sums are stable across order and segment boundaries', () => {
  for (const values of [[1e16, 1, -1e16, 0.25], [-1e16, 1, 0.25, 1e16], [1, 0.25, -1e16, 1e16], [0.25, 1e16, -1e16, 1]]) {
    const s = blank();
    run(s, ...values.map((v, i) => set('A' + (i + 1), v)), formula('B1', 'SUM(A1:A4)'), formula('B2', 'AVERAGE(A1:A4)'), formula('B3', 'B1*4'));
    assert.deepEqual(['B1', 'B2', 'B3'].map(c => read(s, c).value), [1.25, 0.3125, 5]);
    const ranges = ['A1:A3', 'A2:A4'];
    for (const book of [s, reopen(s, { preview: false })]) {
      assert.equal(summary(book, ranges).sum, 1.25);
      for (const windowRows of [1, 2, 3]) {
        const pages = []; let page;
        do {
          page = summary(book, ranges, { windowed: true, windowRows, nextRow: page?.nextRow, expected: page?.expected });
          pages.push(page);
        } while (page.nextRow);
        const total = new NumericSum();
        for (const part of pages.reverse()) for (const value of part.sumComponents) total.add(value);
        assert.equal(total.total(), read(s, 'B1').value);
      }
    }
  }
});

test('C-075 independent horizontal and filtered vertical totals retain their own sources', () => {
  const s = blank();
  run(s, set('A1', 'group'), set('B1', 'value'), set('A2', 'first'), set('B2', 10),
    set('A3', 'second'), set('B3', 17), set('A4', 'first'), set('B4', 8), set('E3', 4), set('F3', 5), set('D3', 999));
  s.apply(change('setAutoFilterColumn', { reference: 'A1:B4', columnId: 0, criteria: { kind: 'values', values: ['first'], blank: false } }));
  s.apply(change('autoSumSelection', { ranges: ['B2:B4', 'E3:F3'] }));
  const book = reopen(s);
  assert.equal(read(book, 'B5').formula.text, 'SUBTOTAL(9,B2:B4)');
  assert.equal(read(book, 'B5').value, 18);
  assert.equal(read(book, 'G3').formula.text, 'SUM(E3:F3)');
  assert.equal(read(book, 'G3').value, 9);
});
