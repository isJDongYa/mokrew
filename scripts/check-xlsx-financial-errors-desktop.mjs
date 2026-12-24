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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { financialErrorFixture, financialErrorSheet, financialResults, verifyFinancialErrors } from './check-xlsx-financial-errors.mjs';

export const xlsxFinancialErrorFixtures = [financialErrorFixture];
const grid = '.worksheet-grid:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';

export async function checkXlsxFinancialErrors({ openOffice, reopenSavedOffice, saveDocument, tree, project, gridValue,
  hit, pressEnter, evaluate, until, ui, shot, resize, passed, savedChecklistSamples }) {
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path = join(project, financialErrorFixture);
  const verifyDisplayedErrors = async (corrected = false) => {
    for (const [address, result] of financialResults) {
      if (typeof result === 'string' && !(corrected && address === 'E4')) {
        await gridValue(financialErrorSheet, address, result);
      }
    }
    await gridValue(financialErrorSheet, 'E26', '-1');
  };
  const verifyCorrected = () => until(async () => {
    const value = await gridValue(financialErrorSheet, 'E4');
    return value !== '' && Math.abs(Number(value) - 2) < 1e-12;
  }, 'show the corrected two-period result');
  await resize(1650, 980);
  await openOffice(financialErrorFixture, grid);
  await gridValue(financialErrorSheet, 'A1', 'CAPITAL GROWTH VALIDATION');
  await gridValue(financialErrorSheet, 'E4', '-444');
  await hit('show spreadsheet editing tools', '.document-mode[aria-label="编辑"]');
  await hit('open Excel formula operations', ribbon + ' [role=tab][aria-label="公式"]');
  await hit('recalculate the investment results', ribbon + ' button[aria-label="计算工作簿"]');
  await verifyDisplayedErrors();
  await shot('xlsx-118-financial-errors-recalculated');
  await pressEnter('.worksheet-formula > input:first-child', 'B4');
  await until(() => evaluate('Boolean(' + ui(grid + ' td[data-cell="B4"].worksheet-active-cell') + ')'), 'select the rate input');
  await pressEnter('.worksheet-formula-input', '0.1');
  await verifyCorrected();
  await saveDocument();
  const bytes = readFileSync(path);
  const native = open(path, bytes);
  try {
    verifyFinancialErrors(native, bytes, new Map([['E4', 2]]));
  } finally {
    native.close();
  }
  await reopenSavedOffice(financialErrorFixture, grid);
  await verifyCorrected();
  await verifyDisplayedErrors(true);
  await shot('xlsx-118-financial-errors-reopened');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'xlsx-118-investment-errors-reopened.xlsx'));
  passed('XLSX-V398');
}
