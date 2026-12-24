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
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

// Run one archive and writer per process. Keep the first workbook open
// during readback to catch shared page caches or leaked worksheet state.
const inputs = new Map([
  ['S7', [100, 4, '06b6655d3867f40912961c81f020f34a079b292233d7983074bcf43ce7654e73']],
  ['S7text', [42500, 4, 'ae4a962f536d13e79d4f1e8ac7ec6c22a1727bd18dfeda65d6cac6027df0fe87']],
  ['S7grid', [400000, 9, '9ddfa6fb7b5f498f0ecdb38cf6e0547adec8a5df114dc73e9acd63fdcf43b483']],
]);
const [folder, name, mode] = process.argv.slice(2);
assert.ok(folder && inputs.has(name) && ['incremental', 'full'].includes(mode));
const [rows, columns, digest] = inputs.get(name);
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const source = join(folder, name + '.xlsx');
const input = readFileSync(source);
assert.equal(sha(input), digest);
const sheet = 'workbook:sheet:1';
const page = (book, rowStart, rowCount = 1) => book.readWorkbookPage({
  sheetId:sheet, rowStart, rowCount, columnStart:1, columnCount:columns,
});
const value = (book, row, column) => page(book, row).rows[0].cells.find(cell => cell.column === column).value;
function inspect(book) {
  const sheets = book.ast().worksheets;
  assert.equal(sheets.size, name === 'S7grid' ? 3 : 1);
  for (const tab of sheets.values()) assert.equal(tab.cells.length, rows * columns);
  assert.equal(page(book, 1, 100).returnedCells, 100 * columns);
  const tail = value(book, rows, 1);
  if (name === 'S7text') assert.equal(tail.length, 3072);
  else for (const row of [1, Math.ceil(rows / 2), rows]) assert.equal(value(book, row, 1), row);
  if (rows > 100) {
    assert.equal(book.readWorkbookView({view:'workbench'}).workbook.sheets[0].maxRow, rows);
    const end = book.readWorkbookView({view:'grid', sheet, rowStart:rows - 9, rowCount:10, columnStart:1, columnCount:columns});
    assert.equal(end.rows.length, 10);
    assert.equal(String(end.rows.at(-1).cells[0].value), String(tail));
  }
  return tail;
}

const folderOut = mkdtempSync(join(tmpdir(), 'xlsx-readback-'));
const target = join(folderOut, name + '.xlsx');
let current, cold;
try {
  current = open(source, input, {paged:true});
  const last = inspect(current);
  assert.equal(value(current, 1, 2), 1);
  current.apply({kind:'sheet.setCell', sheet, cell:'B1', value:9});
  assert.equal(value(current, 1, 2), 9);
  const {bytes, report} = current.compile({mode});
  if (mode === 'incremental') assert.deepEqual(report.unplanned, []);
  writeFileSync(target, bytes, {flag:'wx'});
  const saved = readFileSync(target);
  assert.equal(sha(saved), sha(bytes));
  cold = open(target, saved, {paged:true});
  assert.equal(inspect(cold), last);
  assert.equal(value(cold, 1, 2), 9);
  const ids = [...current.ast().worksheets.keys()];
  assert.deepEqual([...cold.ast().worksheets.keys()], ids);
  assert.equal(sha(readFileSync(source)), digest);
  console.log(JSON.stringify({name, mode, digest, rows, columns, ids, changed:report.changed, unplanned:report.unplanned,
    output:sha(saved), last:sha(String(last)), B1:value(cold, 1, 2)}));
} finally {
  cold?.close();
  current?.close();
  rmSync(folderOut, {recursive:true, force:true});
}
