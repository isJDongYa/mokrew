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
import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { documentCheck, installed } from './document-check.mjs';

export const xlsxPart = file => installed('growth.document.xlsx/dist/engine/xlsxRuntime/' + file);
export const { createXlsxDocumentSession, createEmptyXlsxDocumentSession } = await xlsxPart('session.js');

// Both Strict and Transitional are checked against the local standards
// directory. Missing reference files must not silently disable a test.
export function xlsxSchemaCheck(name, { iso = false } = {}) {
  const { fixtures, output } = documentCheck('xlsx', name);
  const catalog = key => {
    const root = process.env[key];
    if (!root || !['schema1', 'schema4'].every(folder => existsSync(join(root, folder, 'sml.xsd'))))
      throw new Error('Set ' + key + ' to the directory containing both SpreadsheetML schemas');
    return root;
  };
  return { fixtures, reportFile: join(output, 'report.json'), schema: catalog('MOKREW_XLSX_SCHEMA_ROOT'),
    ...(iso ? { iso: catalog('MOKREW_XLSX_2026_SCHEMA_ROOT') } : {}) };
}

function verifyWorkbookInputs(directory, inputs) {
  for (const [name, digest] of inputs) {
    const actual = createHash('sha256').update(readFileSync(join(directory, name))).digest('hex');
    if (actual !== digest) throw new Error('Unexpected workbook content in ' + name);
  }
}

// Identify the fixed standards corpus by content. New workbooks are scanned
// too, but do not change the expected counts for the original inputs.
export function xlsxFixtureBaseline(directory) {
  const samples = JSON.parse(readFileSync(new URL('./xlsx-fixtures.json', import.meta.url), 'utf8'));
  verifyWorkbookInputs(directory, Object.entries(samples));
  return new Set(Object.keys(samples));
}

// Exchange tests are separate from the local fixture suite. Verify the
// complete handoff for a group before evaluating any of its outputs.
export function xlsxReference(group, file) {
  const root = process.env.MOKREW_XLSX_REFERENCES;
  if (!root) throw new Error('Set MOKREW_XLSX_REFERENCES to the archived workbook exchange directory');
  const inputs = JSON.parse(readFileSync(new URL('./xlsx-exchange/inputs.json', import.meta.url), 'utf8'));
  const members = Object.entries(inputs).filter(([key]) => key.startsWith(group + '/'));
  if (!members.length || (file && !Object.hasOwn(inputs, group + '/' + file)))
    throw new Error('Unknown workbook exchange input ' + group + '/' + (file ?? ''));
  verifyWorkbookInputs(root, members);
  return file ? join(root, group, file) : join(root, group);
}
