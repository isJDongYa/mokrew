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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const sample = 'xlsx-135-reference-app-validation-and-numbers.xlsx';
const worksheet = 'Reference checks';
const grid = '.worksheet-grid';
export const xlsxReferenceAppFixtures = [sample];

export async function checkXlsxReferenceApps({ openOffice, reopenSavedOffice, hit, saveDocument, gridValue, shot, passed,
  activeDocument, host, project, savedChecklistSamples, tree, toggleMax }) {
  const path = join(project, sample);
  const sessionModule = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession } = await import(pathToFileURL(sessionModule).href);
  const opener = () => createXlsxDocumentSession(sample, readFileSync(path));
  const before = opener();
  const sheetId = before.ast().workbook.sheets.find(({ name }) => name === worksheet).id;
  assert.equal(before.ast().worksheets.get(sheetId).dataValidations.length, 0);

  async function verifyNumberDisplay() {
    for (const [cell, value] of [
      ['B4', '1900-02-28'], ['B5', '1900-02-29'], ['B6', '1900-03-01'],
      ['B7', '1234567890123460'], ['B8', '1.23456789012346000'],
    ]) {
      await gridValue(worksheet, cell, value);
    }
  }
  await openOffice(sample, grid);
  await verifyNumberDisplay();
  await hit('edit the reference workbook', 'button.document-mode[aria-label="编辑"]');
  const id = await activeDocument();
  await host.runtime.dispatch('document.command', { id, command: {
    kind: 'document.batch', commands: [
      { kind: 'sheet.setDataValidation', sheetId, source: 'base', ranges: ['B10:B11'], type: 'list', formula1: '"Ready,Hold"',
        showDropDown: false, showInputMessage: true, promptTitle: 'Review status', prompt: 'Choose Ready or Hold',
        showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Restricted value', error: 'Choose Ready or Hold' },
      { kind: 'sheet.setComment', sheetId, cell: 'B13', author: 'Mokrew Fixture',
        text: { kind: 'plain', text: 'Mokrew edited this note at B13' } },
    ],
  } });
  await verifyNumberDisplay();
  await saveDocument();
  const saved = opener();
  const model = saved.ast().worksheets.get(sheetId);
  assert.deepEqual(model.dataValidations.map(({ ranges, formula1 }) => [ranges, formula1]), [[['B10:B11'], '"Ready,Hold"']]);
  assert.ok(model.comments.some(note => note.reference === 'B13' && note.text.text === 'Mokrew edited this note at B13'));
  assert.equal(model.cells.find(cell => cell.reference === 'B7').content.value, 1234567890123456);
  assert.equal(model.cells.find(cell => cell.reference === 'B8').content.lexical, '1.234567890123456789');
  await reopenSavedOffice(sample, grid);
  await verifyNumberDisplay();
  await gridValue(worksheet, 'B13', 'Note anchor');
  await shot('xlsx-135-reference-checks-reopened');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'Mokrew-reference-135.xlsx'));
  const reference = process.env.MOKREW_XLSX_REFERENCE_WITNESS;
  if (reference) {
    assert.deepEqual(readFileSync(path), readFileSync(reference), 'Both external readers and Mokrew must open the same bytes');
    passed('XLSX-V013', 'XLSX-V014', 'XLSX-V025', 'XLSX-V027', 'XLSX-V415');
  }
  await toggleMax(false);
}
