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
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../../document-check.mjs';

// A damaged full installation must never be classified as a PPTX-only build.
export function hasWorkbookEditor(tree) {
  const bytes = readFileSync(join(tree, 'tree-lock.json'));
  assert.equal(createHash('sha256').update(bytes).digest('hex'), readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim());
  const { selection, packages } = JSON.parse(bytes);
  assert.ok(Array.isArray(selection.formats) && selection.formats.includes('pptx'));
  const selected = selection.formats.includes('xlsx');
  const name = '@mokrew/growth.document.xlsx';
  const root = join(tree, 'node_modules', name);
  assert.equal(Object.hasOwn(packages, name), selected, 'XLSX package and format selection disagree');
  assert.equal(existsSync(root), selected, 'XLSX installation and format selection disagree');
  if (selected) {
    const entry = 'dist/engine/xlsxRuntime/session.js';
    assert.ok(packages[name].files.includes(entry) && existsSync(join(root, entry)), 'Missing installed XLSX editor');
  }
  return selected;
}

// Parse the actual embedded bytes, independently of the live chart and its caches.
// Load on demand so the core suite's archive and mutation probes see this reader.
export async function checkEmbeddedCells(bytes, sheetName, expected) {
  const { parseChartWorkbookAst } = await installed('document/dist/drawing/chartWorkbook.js');
  const book = parseChartWorkbookAst(bytes);
  const sheet = book.sheets.find(item => item.name === sheetName);
  assert.ok(sheet, 'Missing embedded worksheet ' + sheetName);
  for (const [ref, value] of Object.entries(expected)) {
    assert.equal(sheet.cells[ref]?.value, value, sheetName + '!' + ref);
  }
}
