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

export const financialErrorFixture = 'xlsx-118-investment-formula-errors.xlsx';
export const financialErrorSheet = 'Capital review';
export const financialResults = new Map([
  ...Array.from({length: 6}, (_, i) => ['E' + (i + 4), '#NUM!']),
  ...Array.from({length: 3}, (_, i) => ['E' + (i + 10), '#VALUE!']),
  ['E13', '#DIV/0!'],
  ...Array.from({length: 5}, (_, i) => ['E' + (i + 14), '#NUM!']),
  ...Array.from({length: 3}, (_, i) => ['E' + (i + 19), '#VALUE!']),
  ['E22', '#DIV/0!'],
  ['E23', 2], ['E24', 0.1], ['E25', -0.1], ['E26', -1],
]);

export function verifyFinancialErrors(workbook, bytes, corrections = new Map()) {
  const sheet = [...workbook.ast().worksheets.values()].find(sheet => sheet.name === financialErrorSheet);
  assert.ok(sheet);
  const cells = new Map(sheet.cells.map(cell => [cell.reference, cell]));
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  for (const [address, baseline] of financialResults) {
    const expected = corrections.get(address) ?? baseline;
    const row = Number(address.slice(1));
    const name = row <= 13 || row === 23 ? 'PDURATION' : 'RRI';
    const cell = cells.get(address);
    assert.equal(cell.formula.text, `_xlfn.${name}(B${row},C${row},D${row})`);
    if (typeof expected === 'string') {
      assert.equal(cell.content.kind, 'error', address);
      assert.equal(cell.content.code, expected, address);
      assert.match(xml, new RegExp(`<c r="${address}"[^>]* t="e"[^>]*><f>[^<]+</f><v>${expected.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}</v>`, 'u'));
    } else {
      assert.equal(cell.content.kind, 'number', address);
      assert.ok(Math.abs(cell.content.value - expected) < 1e-12, address);
    }
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-financial-errors');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const fixture = join(fixtures, financialErrorFixture);
  test('XLSX-V398 distinguishes numeric-domain, type and upstream errors in both financial extensions', () => {
    const workbook = open(fixture, readFileSync(fixture));
    let reopened;
    try {
      const sheet = [...workbook.ast().worksheets.values()][0];
      assert.equal(sheet.cells.find(cell => cell.reference === 'E4').content.value, -444);
      assert.ok(workbook.apply({kind: 'workbook.recalculate'}).changed);
      const checked = workbook.save();
      const validated = open(fixture, checked);
      try {
        verifyFinancialErrors(validated, checked);
      } finally {
        validated.close();
      }
      workbook.apply({kind: 'sheet.setCell', sheet: sheet.id, cell: 'B4', value: 0.1});
      workbook.apply({kind: 'sheet.setCell', sheet: sheet.id, cell: 'B14', value: 2});
      const corrected = workbook.save();
      reopened = open(fixture, corrected);
      verifyFinancialErrors(reopened, corrected, new Map([['E4', 2], ['E14', 0.1]]));
      mkdirSync(output, {recursive: true});
      writeFileSync(join(output, 'xlsx-118-native-errors-reopened.xlsx'), corrected);
    } finally {
      reopened?.close();
      workbook.close();
    }
  });
}
