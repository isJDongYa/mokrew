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
import { copyFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'xlsx-47-retention-draft-journey.xlsx';
export const xlsxCoreCommandFixtures = [fixture];
const grid = '.worksheet-grid:not([hidden])';
const nameBox = '.worksheet-formula:not([hidden]) > input:first-child';
const formulaBar = '.worksheet-formula:not([hidden]) > .worksheet-formula-input';
const editing = '.worksheet-formula-editing:not([hidden])';
const currentTab = '[data-view=document] .tab[data-active=true]';
const cell = address => grid + ' td[data-cell=' + JSON.stringify(address) + ']';
const mode = label => 'button.document-mode[aria-label=' + JSON.stringify(label) + ']';

export async function checkXlsxCoreCommands({ openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until, shot,
  hit, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, ui, passed }) {
  const tab = () => evaluate(`[
    ${ui(currentTab)}?.dataset.tabKey,
    document.querySelectorAll('[data-view=document] .tab').length,
  ]`);
  const status = () => host.runtime.dispatch('document.status', { id });
  const value = address => evaluate(ui(cell(address)) + '?.textContent.trim()');
  const select = async (reference, active = reference) => {
    await pressEnter(nameBox, reference);
    await until(() => evaluate(`${ui(nameBox)}?.value === ${JSON.stringify(active)}
      && Boolean(${ui(cell(active) + '.worksheet-active-cell')})`), 'active worksheet selection ' + reference);
  };
  const showFormula = () => until(() => evaluate(`${ui(formulaBar)}?.value === '=C3+C4'
    && ${ui(cell('C2'))}?.textContent === '946'`), 'the formula bar and calculated cell show one native edit');

  await resize(1480, 940);
  await openOffice(fixture, grid);
  const id = await activeDocument();
  const originalTab = await tab();
  const opening = await status();
  assert.equal(opening.mode, 'read');
  await until(async () => await value('B2') === 'Pending inspection', 'the original read-only cell is visible');
  await mouseClick(cell('B2'));
  assert.equal(await evaluate(ui(formulaBar) + '.readOnly'), true);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'F2', code: 'F2', windowsVirtualKeyCode: 113 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'F2', code: 'F2', windowsVirtualKeyCode: 113 });
  assert.equal(await evaluate('Boolean(' + ui(cell('B2') + ' input') + ')'), false);
  await assert.rejects(() => host.runtime.dispatch('document.command', { id, revision: opening.revision,
    command: { kind: 'sheet.setCell', sheet: 'workbook:sheet:1', cell: 'B2', value: 'Blocked read-only write' } }), /文档处于只读模式/u);
  assert.deepEqual(await status(), opening);
  assert.equal(await value('B2'), 'Pending inspection');
  await shot('xlsx-47-core-read-only-command-blocked');
  passed('XLSX-E019');

  await hit('enter editing in the active worksheet tab', mode('编辑'));
  await until(() => evaluate('Boolean(' + ui(editing) + ')'), 'editing toolbar opens');
  assert.deepEqual(await tab(), originalTab);
  assert.equal(await activeDocument(), id);
  assert.equal((await status()).mode, 'edit');
  passed('XLSX-E001');

  await select('B2:C4', 'B2');
  const highlighted = grid + ' td[aria-selected="true"]';
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(highlighted)}),
    cell => cell.dataset.cell).sort()`), ['B2', 'B3', 'B4', 'C2', 'C3', 'C4']);
  await shot('xlsx-47-core-name-box-range');
  passed('XLSX-E032');

  await select('C2');
  const beforeFormula = await status();
  await pressEnter(formulaBar, '=C3+C4');
  await until(() => evaluate('Boolean('+ui(cell('C3')+'.worksheet-active-cell')+')'),'Enter commits the formula and advances to C3');
  await select('C2');
  await showFormula();
  const afterFormula = await status();
  assert.equal(afterFormula.cursor, beforeFormula.cursor + 1);
  assert.ok(afterFormula.revision > beforeFormula.revision);
  assert.equal(await value('C3'), '414');
  assert.equal(await value('C4'), '532');
  await saveDocument();
  await reopenSavedOffice(fixture, grid);
  await select('C2');
  await showFormula();
  const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'grid',
    sheet: 'workbook:sheet:1', rowStart: 2, rowCount: 1, columnStart: 3, columnCount: 1 });
  const [reopened] = content.rows[0].cells;
  assert.equal(reopened.ref, 'C2');
  assert.equal(reopened.formula, 'C3+C4');
  assert.equal(reopened.rawValue, '946');
  if (savedChecklistSamples)
    copyFileSync(join(project, fixture), join(savedChecklistSamples, 'xlsx-47-native-formula-bar-reopened.xlsx'));
  await shot('xlsx-47-core-formula-bar-reopened');
  passed('XLSX-E033');
}
