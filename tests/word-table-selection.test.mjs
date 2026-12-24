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
import { retainedWordCells, wordCellClearPlan } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-table-selection.js';

const paragraph = (id, text) => ({ id, text, type: 'paragraph', runs: [{ text }] });
const cell = (id, ...blocks) => ({ id, blocks });
const table = (...cells) => ({ id: 't', type: 'table', rows: [{ id: 'r', cells }] });
const selected = new Set(['a', 'b']);
const range = { startCellId: 'a', endCellId: 'b', gridRowId: 'r', gridColumn: 0 };

test('a logical table selection survives a text change and undo but never moves to another table', () => {
  for (const value of ['左', '', '左', '右']) {
    const content = table(cell('a', paragraph('p', value)), cell('b', paragraph('q', '')));
    assert.deepEqual(retainedWordCells(range, content, 't'), range);
    assert.equal(retainedWordCells(range, content, 'another'), undefined);
    assert.equal(retainedWordCells({ ...range, gridRowId: 'removed' }, content, 't'), undefined);
  }
  for (const edited of [undefined, table(), table(cell('a')), table(cell('b')), table({ ...cell('a'), colSpan: 2 })])
    assert.equal(retainedWordCells(range, edited, 't'), undefined);
});

test('clear cells makes one checked AST command including nested text and leaving empty formatting alone', () => {
  const nested = { ...table(cell('inner', paragraph('q', '乙'))), id: 'child' };
  const content = table(cell('a', paragraph('p', '甲🙂')), cell('b', paragraph('blank', ''), nested), cell('c', paragraph('r', '留')));
  const before = structuredClone(content);
  assert.deepEqual(wordCellClearPlan({}, content, selected), { command: {
    kind: 'word.replaceFoundRanges', replacement: '', keepEmptyFormat: true, ranges: [
      { paragraphId: 'p', startOffset: 0, endOffset: 3, expected: '甲🙂' },
      { paragraphId: 'q', startOffset: 0, endOffset: 1, expected: '乙' },
    ],
  } });
  assert.deepEqual(content, before);
  assert.equal(wordCellClearPlan({}, table(cell('a', paragraph('p', '')), cell('b')), selected), undefined);
});

test('stale endpoints, protected documents and unsupported descendants block the entire cell edit', () => {
  const a = cell('a', paragraph('p', 'unchanged'));
  const b = cell('b', paragraph('b1', 'unchanged'));
  const blocked = (word, content) => {
    const plan = wordCellClearPlan(word, content, selected);
    assert.ok(plan?.blocked && !plan.command);
  };
  blocked({ trackChanges: true }, table(a, b));
  blocked({ settings: { documentProtection: { enforcement: true } } }, table(a, b));
  blocked({}, table(a));
  for (const change of [{ parentContentControlId: 'field' }, { reviewMarkers: [{}] }, { runs: [{ image: {} }] }])
    blocked({}, table(a, cell('b', table(cell('inner', { ...paragraph('q', '保留'), ...change })))));
});
