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
import { installed } from '../scripts/document-check.mjs';

const { cacheItem } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/pivotResultTypes.js');

test('XLSX pivot cache dates preserve wall time, explicit offsets and the workbook epoch', () => {
  const entries = ['1904-01-02T12:00:00', '1904-01-02T14:00:00+02:00', '1904-01-02T12:00:00Z'];
  const field = { sharedItems: entries, sharedItemTypes: ['d', 'd', 'd'] };
  for (const index of entries.keys()) {
    assert.equal(cacheItem(field, index, '1904'), 1.5);
    assert.equal(cacheItem(field, index, '1900'), 1463.5);
  }
  const group = { items: ['1904-01-02T00:00:00.500Z'], itemTypes: ['d'] };
  assert.equal(cacheItem({ ...field, group }, 0, '1904'), 1 + 0.5 / 86400);
  assert.equal(cacheItem({ sharedItems: entries }, 0, '1904'), entries[0]);
  assert.equal(cacheItem({ sharedItems: ['bad-date'], sharedItemTypes: ['d'] }, 0, '1904'), 'bad-date');
});
