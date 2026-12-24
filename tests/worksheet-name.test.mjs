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
import test from 'node:test';
import { worksheetNameIssue, reserveWorksheetName, availableWorksheetName } from '../dist/tree/node_modules/@mokrew/xlsx-shared/dist/worksheet-name.js';

test('worksheet names use one code point limit across file parsing, edit and import', () => {
  const ideograph = '𠮷';
  assert.equal(worksheetNameIssue(ideograph.repeat(31)), undefined);
  assert.equal(worksheetNameIssue(ideograph.repeat(32)), 'length');
  assert.equal(worksheetNameIssue(''), 'empty');
  for (const symbol of '\\/*?:[]\u0000\u0003') assert.equal(worksheetNameIssue('a' + symbol + 'b'), 'characters');
  for (const value of ["'left", "right'"]) assert.equal(worksheetNameIssue(value), 'characters');
  assert.equal(worksheetNameIssue("It's Friday"), undefined);
});

test('worksheet collisions preserve whole characters and sanitize every generated candidate', () => {
  const title = '𠮷'.repeat(31);
  const taken = new Set([title, 'sheet', 'a_b']);
  const copy = availableWorksheetName(title, taken);
  assert.equal(copy, '𠮷'.repeat(27) + ' (2)');
  assert.equal(worksheetNameIssue(copy), undefined);
  const query = value => reserveWorksheetName(value, taken, 'Sheet', 'query');
  assert.equal(query(title), '𠮷'.repeat(29)+'_2');
  assert.equal(query(' A/B '), 'A_B_2');
  assert.equal(query(" 'A\u0003B' "), 'A_B_3');
  assert.equal(query("''"), 'Sheet_2');
  assert.equal(availableWorksheetName('𠮷'.repeat(30)+"'x", taken), '𠮷'.repeat(30));
});
