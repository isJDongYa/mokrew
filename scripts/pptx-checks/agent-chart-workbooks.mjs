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
// Independent check of saved presentations using the full package's XLSX reader.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { unzipSync } from 'fflate';
import { buildId, installed } from '../document-check.mjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';

const { createXlsxDocumentSession } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const files = process.argv.slice(2);
assert.ok(files.length, 'Provide the saved PPTX paths with adjacent Agent JSON receipts');
let checked = 0;
for (const path of files) {
  const { output, books } = JSON.parse(readFileSync(path + '.json', 'utf8'));
  const saved = readFileSync(path);
  assert.equal(sha256(saved), output);
  const parts = unzipSync(saved);
  assert.ok(books.length === 1 || books.length === 2);
  for (const { partPath, cells } of books) {
    assert.deepEqual(Object.keys(cells).sort(), ['B2', 'B3', 'B4', 'C2', 'C3', 'C4']);
    const session = createXlsxDocumentSession('Workbook.xlsx', parts[partPath]);
    try {
      const { workbook, worksheets } = session.ast();
      const sheet = workbook.sheets.find(item => item.name === 'Chart Data');
      const rows = worksheets.get(sheet.id).cells;
      for (const [ref, value] of Object.entries(cells)) {
        assert.equal(rows.find(item => item.reference === ref).content.value, value, partPath + '!' + ref);
        checked++;
      }
    } finally { session.close(); }
  }
}
console.log(JSON.stringify({ tree: buildId(), presentations: files.length, checked }));
