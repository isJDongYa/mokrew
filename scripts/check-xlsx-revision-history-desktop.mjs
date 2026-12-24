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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { xlsxRevisionHistoryFixture } from './check-xlsx-revision-history.mjs';

export const xlsxRevisionHistoryFixtures = [xlsxRevisionHistoryFixture];

export async function checkXlsxRevisionHistory({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit, click,
  gridValue, resize, toggleMax, pressEnter, project, savedChecklistSamples, passed }) {
  const grid = '.worksheet-grid';
  const reader = '.document-reading-controls button[aria-label="工作簿修订历史"]';
  const ribbon = '.document-ribbon button[aria-label="工作簿修订历史"]';
  const dialog = '.sheet-revision-history';
  const records = dialog + ' .sheet-revision-record';
  const namebox = '.worksheet-formula > input:first-child';
  const formula = '.worksheet-formula-input';
  const td = address => grid + ' td[data-cell=' + JSON.stringify(address) + ']';
  let pass = 0;
  async function select(address) {
    await pressEnter(namebox, address);
    await until(() => evaluate('Boolean(' + ui(td(address) + '.worksheet-active-cell') + ')'), 'select worksheet cell ' + address);
  }
  async function show(control) {
    await hit('open the shared workbook revision dialog', control);
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(records) + ').length === 16'),
      'paint the history from the two native revision logs');
  }
  async function checkRows() {
    const content = await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(records) + '), '
      + 'record => [record.dataset.revisionKind, record.textContent])');
    assert.equal(new Set(content.map(([kind]) => kind)).size, 12);
    assert.ok(content.some(([kind, value]) => kind === 'rcc' && value.includes('Ana Li') && value.includes('120') && value.includes('142')));
    assert.ok(content.some(([kind, value]) => kind === 'rcc' && value.includes('Noah Park') && value.includes('=B4*2') && value.includes('=B4*3')));
    assert.ok(content.some(([kind, value]) => kind === 'ris' && value.includes('#12') && value.includes('Archive')));
    assert.ok(content.some(([kind, value]) => kind === 'rcft' && value.includes('撤销已恢复')));
    await click(dialog + ' details summary');
    assert.equal(await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(dialog + ' details li') + '), node => node.textContent).join(" | ")'),
      'Ana Li · 2026-02-04T11:15:00Z | Noah Park · 2026-02-05T10:20:30+08:00');
    await until(() => evaluate(ui(dialog + ' .sheet-revision-rows') + '?.clientHeight >= 200 && ' + ui(dialog)
      + '?.getAnimations().every(animation => animation.playState === \"finished\")'), 'display a full readable revision list');
    await shot('xlsx-55-shared-workbook-revisions-' + ++pass);
  }
  async function filterRevenue() {
    await hit('show the current cell revision timeline', dialog + ' button[aria-label="当前单元格 · B4"]');
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(records) + ').length === 2'),
      'filter the rendered history to the selected Revenue cell');
    const content = await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(records) + '), node => node.innerText)');
    assert.ok(content[0].includes('Revenue!B4') && content[0].includes('120') && content[0].includes('142') && content[0].includes('已审阅'));
    assert.ok(content[1].includes('Revenue!B4:B5 B8'));
    await until(() => evaluate(ui(dialog) + '?.getAnimations().every(animation => animation.playState === \"finished\")'),
      'settle the current cell revision display');
    await shot('xlsx-55-cell-history-' + pass);
  }

  await resize(1650, 1000);
  await openOffice(xlsxRevisionHistoryFixture, grid);
  const file = join(project, xlsxRevisionHistoryFixture);
  const source = unzipSync(readFileSync(file));
  await gridValue('Revenue', 'B4', '142');
  await show(reader);
  await checkRows();
  await hit('go from the historical Inventory id to physical worksheet cell C8',
    dialog + ' .sheet-revision-record[data-revision-kind=rcc] button[aria-label="Inventory!C8"]');
  await until(() => evaluate(ui(td('C8') + '.worksheet-active-cell') + '?.innerText.trim() === "Critical stock"'),
    'navigate from the revision record to the real Inventory cell');
  await gridValue('Revenue', 'B4', '142');
  await select('B4');
  await show(reader);
  await filterRevenue();
  await click(dialog + ' header button');

  await hit('edit the actual worksheet input', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'mount the editable worksheet');
  await select('B4');
  await pressEnter(formula, '183');
  await gridValue('Revenue', 'B4', '183');
  await gridValue('Revenue', 'B5', '549');
  // Enter commits and advances the focus. Inspect the changed cell, not its formula dependent.
  await until(() => evaluate('Boolean(' + ui(td('B5') + '.worksheet-active-cell') + ')'), 'advance to B5 after entering the new value');
  await select('B4');
  await hit('open the Review ribbon', '.document-ribbon [role=tab][aria-label="审阅"]');
  await show(ribbon);
  await filterRevenue();
  await click(dialog + ' header button');
  await saveDocument();
  const final = unzipSync(readFileSync(file));
  for (const part of Object.keys(source).filter(path => path.includes('/revisions/') || path === 'xl/_rels/workbook.xml.rels')) {
    assert.deepEqual(final[part], source[part], part);
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, xlsxRevisionHistoryFixture));
  }
  await reopenSavedOffice(xlsxRevisionHistoryFixture, grid);
  await gridValue('Revenue', 'B4', '183');
  await gridValue('Revenue', 'B5', '549');
  await select('B4');
  if (!await evaluate('Boolean(' + ui(reader + ':not([hidden])') + '?.getClientRects().length)')) {
    await hit('switch back to read mode after reopening', 'button.document-mode[aria-label="只读"]');
  }
  await show(reader);
  await checkRows();
  await filterRevenue();
  await click(dialog + ' header button');
  await toggleMax(false);
  await resize(1280, 900);
  passed('XLSX-P171', 'XLSX-P172', 'XLSX-P173', 'XLSX-P174', 'XLSX-E285', 'XLSX-E286');
}
