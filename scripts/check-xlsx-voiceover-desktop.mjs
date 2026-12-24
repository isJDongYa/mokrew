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
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const workbook = 'xlsx-108-harbor-budget-comparison.xlsx';
const sheet = 'Harbor Budget';
const updated = 'North pier budget';
const surface = '.worksheet-grid:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const address = '.worksheet-formula > input:first-child';
const formula = '.worksheet-formula-input';
export const xlsxVoiceOverFixtures = [workbook];

export async function checkXlsxVoiceOver({ openOffice, reopenSavedOffice, saveDocument, hit, pressEnter, evaluate,
  until, ui, project, gridValue, shot, desktopPid, passed }) {
  assert.equal(process.platform, 'darwin');
  assert.ok(process.env.MOKREW_VOICEOVER_SIGNAL_DIR);
  const directory = resolve(process.env.MOKREW_VOICEOVER_SIGNAL_DIR);
  const ready = join(directory, 'ready.json');
  const verification = join(directory, 'verification.json');
  mkdirSync(directory, { recursive: true });
  assert.ok(!existsSync(ready) && !existsSync(verification), 'Use a clean directory for each real VoiceOver run');
  await openOffice(workbook, surface);
  await hit('open spreadsheet editing tools', '.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(formula + ':not([readonly]):not(:disabled)') + ')'), 'enable native formula input');
  await pressEnter(address, 'A4');
  await until(() => evaluate(ui(surface + ' .worksheet-active-cell') + '?.dataset.cell==="A4"'), 'select the caption cell');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await pressEnter(formula, updated);
  await gridValue(sheet, 'A4', updated);
  await saveDocument();
  const bytes = readFileSync(join(project, workbook));
  assert.match(strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']), /North pier budget/u);
  copyFileSync(join(project, workbook), join(directory, 'xlsx-108-voiceover-reopened.xlsx'));
  await reopenSavedOffice(workbook, surface);
  await gridValue(sheet, 'A4', updated);
  await hit('open spreadsheet editing tools again', '.document-mode[aria-label="编辑"]');
  await hit('open formula ribbon', ribbon + ' [role=tab][aria-label="公式"]');
  await pressEnter(address, 'A4');
  await until(() => evaluate(ui(surface + ' [role=status]') + '?.textContent==='+
    JSON.stringify(sheet + ' · A4 · ' + updated)), 'expose the reopened active cell to the screen reader');
  await shot('xlsx-403-native-grid-and-formula-tools');
  writeFileSync(ready, JSON.stringify({ pid: desktopPid, workbook, sheet, updated }) + '\n');

  await until(() => existsSync(verification), 'actual VoiceOver captions for the reopened grid and control', 20 * 60 * 1000);
  const proof = JSON.parse(readFileSync(verification, 'utf8'));
  assert.equal(proof.pid, desktopPid);
  assert.equal(proof.reader, 'macOS VoiceOver');
  assert.match(proof.cell, /North pier budget/i);
  assert.match(proof.tool, /计算工作簿|recalculat/i);
  passed('XLSX-V403');
}
