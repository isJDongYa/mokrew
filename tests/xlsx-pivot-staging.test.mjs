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
import { createEmptyXlsxDocumentSession, createXlsxDocumentSession } from '../scripts/xlsx-session.mjs';

function identities(doc) {
  const { pivotTables, pivotCacheDefinitions } = doc.ast().workbook.advancedData;
  return [pivotTables, pivotCacheDefinitions].map(parts => parts.map(
    ({ id, relationshipId, partPath, cacheId }) => ({ id, relationshipId, partPath, cacheId })
  ));
}

test('two pending pivot tables keep distinct worksheet and workbook links after both save modes', t => {
  const file = 'two-pivots.xlsx';
  const doc = createEmptyXlsxDocumentSession(file, { preview: false });
  t.after(() => doc.close());
  const sheet = doc.ast().workbook.sheets[0].id;
  doc.apply({ kind: 'sheet.setRange', sheet, startCell: 'A1', values: [
    ['Product', 'Price'], ['Oak', 10], ['Ash', 5], ['Oak', 7],
  ] });
  for (const destination of ['D1', 'G1']) {
    doc.apply({
      kind: 'sheet.createPivotTable', sheetId: sheet, sourceSheetId: sheet,
      range: 'A1:B4', rowField: 0, columnField: null, valueField: 1, subtotal: 'sum', destination,
    });
  }
  const pending = identities(doc);
  for (const parts of pending) {
    assert.equal(parts.length, 2);
    assert.equal(new Set(parts.map(part => part.relationshipId)).size, 2);
  }
  for (const mode of ['full', 'incremental']) {
    const reopened = createXlsxDocumentSession(file, doc.compile({ mode }).bytes, { preview: false });
    try {
      assert.deepEqual(identities(reopened), pending);
    } finally {
      reopened.close();
    }
  }
});
