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
