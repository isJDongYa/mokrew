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

export const sharedPivotFixture = 'xlsx-117-shared-harbor-pivot.xlsx';

export function sharedPivotFixtureParts(ast) {
  const { pivotTables, pivotCacheDefinitions } = ast.workbook.advancedData;
  const port = pivotTables.find(table => table.name === 'PortTotals');
  const shift = pivotTables.find(table => table.name === 'ShiftTotals');
  assert.ok(port && shift);
  assert.equal(port.cacheId, shift.cacheId);
  const cache = pivotCacheDefinitions.find(item => item.cacheId === port.cacheId);
  assert.ok(cache?.records?.partPath);
  return { port: port.partPath, shift: shift.partPath, cache: cache.partPath, records: cache.records.partPath };
}
