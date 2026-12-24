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
// Inspect individual saved generations. The archive's document names are
// historical labels. All files and receipts are addressed by their SHA-256.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId, documentCheck } from './document-check.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { observeBasic } from './pptx-handoff-basic.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass a directory with the archived stages, manifests and receipts');
const directory = resolve(process.argv[2]);
const { output } = documentCheck('pptx', 'paired-stages');
const path = join(output, 'independent.json');
verifyParts('paired-stages', [directory, path], { schemas: false });
const { states } = JSON.parse(readFileSync(path));
const { createPptxDocumentSession: open } = await session();
const records = [];

function inspectCharts(deck, state) {
  const { charts, tables, order } = observeBasic(state.code, deck);
  assert.equal(tables.length, Object.keys(state.tables).length);
  assert.equal(charts.length, Object.keys(state.charts).length);
  for (const table of tables) {
    const expected = state.tables[order.indexOf(table.slideId) + 1];
    const cells = Object.fromEntries(table.grid.flatMap((row, r) =>
      row.map((value, c) => ['R' + (r + 1) + 'C' + (c + 1), [value]])));
    assert.deepEqual(cells, expected.cells);
    const [, style] = expected.target.find(([name]) => name === 'rPr');
    assert.deepEqual(table.runs, [[cells.R2C2[0], ['1', 'true'].includes(style.b)]]);
  }
  for (const chart of charts) {
    const { bindings, rows } = state.charts[order.indexOf(chart.slideId) + 1];
    assert.equal(chart.chart, bindings.chart.part);
    assert.equal(chart.book, bindings.book.part);
    assert.equal(chart.series.length, 2);
    for (const item of chart.series) {
      const channel = kind => rows.filter(([series, name]) => series === String(item.index) && kind === name);
      assert.deepEqual(item.formula, ['tx', 'val', 'cat'].map(kind => channel(kind)[0][2]));
      assert.equal(item.name, channel('tx')[0][5]);
      assert.deepEqual(item.categories, channel('cat').map(row => row[5]));
      assert.deepEqual(item.values, channel('val').map(row => Number(row[5])));
    }
  }
}

function inspectShow(deck, expected) {
  assert.deepEqual(deck.slides.map(s => s.id), expected.order);
  assert.deepEqual(deck.slides.map(s => !!s.hidden), [false, false, true, false, false]);
  assert.deepEqual(deck.customShows.map(s => [s.name, s.slideIds]), [[expected.show, expected.route]]);
  assert.equal(deck.slides[1].elements.find(s => s.id === '2').text, expected.heading);
}

for (const [hash, expected] of Object.entries(states)) {
  test(expected.code + ' saved stage ' + hash.slice(0, 12), () => {
    const filename = join(directory, hash + '.pptx');
    const raw = readFileSync(filename);
    assert.equal(sha256(raw), hash);
    const doc = open(filename, raw);
    try {
      const { presentation } = doc.ast();
      if (expected.code === 'P054') inspectShow(presentation, expected);
      else inspectCharts(presentation, expected);
      assert.equal(doc.state().dirty, false);
      assert.equal(sha256(doc.serialize()), hash);
      records.push({ hash, code: expected.code, pages: presentation.slides.length });
    } finally { doc.close(); }
    assert.equal(sha256(readFileSync(filename)), hash);
  });
}

test('All saved chart and show generations are present', () => {
  assert.equal(records.length, 40);
  assert.equal(records.filter(row => row.code === 'P054').length, 13);
  writeFileSync(join(output, 'native.json'), JSON.stringify({ build: buildId(), records }, null, 2) + '\n');
});
