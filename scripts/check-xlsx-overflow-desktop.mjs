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

const name = 'xlsx-50-depth-review-numeric-overflow.xlsx';
export const xlsxOverflowFixtures = [name];
const cell = ref => `.worksheet-grid td[data-cell="${ref}"]`;
const formula = '.worksheet-formula-input';

export async function checkXlsxOverflow({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, valueOf, mousePoint, call, resize, project, savedChecklistSamples, host, ui, waitForForm, tree }) {
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const file = join(project, name);
  const read = () => createXlsxDocumentSession(file, readFileSync(file));
  const original = read();
  const sheetId = original.ast().workbook.sheets[0].id;
  const formats = session => session.ast().worksheets.get(sheetId).cellPresentations;
  assert.equal(formats(original).get('B2').displayValue, '631,984,532.12500');
  assert.deepEqual(original.ast().worksheets.get(sheetId).cells.find(item => item.reference === 'C2').content,
    { kind: 'error', code: '#DIV/0!' });
  assert.match(formats(original).get('D2').displayValue, /^2026-/u);
  await resize(1640, 990);
  await openOffice(name, cell('C3'));
  const readPaint = ref => evaluate(`(() => { const n = ${ui(cell(ref))}; return { text:n.querySelector('.worksheet-cell-text')?.textContent, display:n.dataset.cellDisplay } })()`);
  assert.equal((await readPaint('B2')).display, 'width-overflow');
  assert.match((await readPaint('B2')).text, /^#+$/u);
  assert.equal((await readPaint('D2')).display, 'width-overflow');
  assert.match((await readPaint('D2')).text, /^#+$/u);
  assert.deepEqual(await readPaint('C2'), { text:'#DIV/0!', display:'error' });
  assert.deepEqual(await readPaint('C3'), { text:'#N/A', display:'error' });
  assert.equal((await readPaint('B4')).text, '12.50');
  await shot('xlsx-50-overflow-and-errors');
  await hit('edit the workbook column width', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'worksheet editing is active');
  await hit('Home ribbon', '.document-ribbon-tabs [role=tab][aria-label="开始"]');
  const setWidth = async (address, previous, width) => {
    await click(cell(address));
    await until(() => evaluate('Boolean(' + ui(cell(address) + '.worksheet-active-cell') + ')'), 'selected ' + address);
    if (address === 'B2') assert.equal(await evaluate(ui(formula) + '.value'), '631984532.125');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    await hit('column width command', '.document-ribbon [data-office-command="列宽"]:not(:disabled)');
    assert.equal(await evaluate(ui('.form-popover [aria-label="字符数"]') + '.valueAsNumber'), previous);
    await valueOf('.form-popover [aria-label="字符数"]', String(width));
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  };
  const widen = async (address, width, display) => {
    await setWidth(address, 7, width);
    await until(async () => (await readPaint(address)).text === display, 'widened native column now displays ' + address);
    assert.equal((await readPaint(address)).display, undefined);
  };
  await widen('B2', 25, formats(original).get('B2').displayValue);
  await widen('D2', 18, formats(original).get('D2').displayValue);
  // Pixel-to-character rounding used to shrink fractional widths on confirmation.
  const fractional = 8.7109375;
  const header = '.worksheet-grid [data-axis="column"][data-index="1"]';
  const size = () => evaluate(ui(header) + '?.getBoundingClientRect().width');
  const initial = await size();
  await setWidth('A2', 18, fractional);
  await until(async () => (await size()) < initial, 'fractional width applied');
  const before = await size();
  const at = await mousePoint(header);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'right',buttons:2,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'right',clickCount:1});
  await hit('column width from column header', '[role=menuitem][aria-label="列宽"]');
  assert.equal(await evaluate(ui('.form-popover input[type=number]') + '.valueAsNumber'), fractional);
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  await until(async () => (await size()) === before, 'confirmation preserves the fractional width');
  await saveDocument();
  const saved = read();
  const width = (session, column) => session.ast().worksheets.get(sheetId).columnRanges.find(item => item.min <= column && item.max >= column).width;
  assert.deepEqual([width(saved, 1), width(saved, 2), width(saved, 4)], [fractional,25,18]);
  for (const ref of ['B2','C2','C3','D2']) assert.deepEqual(formats(saved).get(ref), formats(original).get(ref));
  const status = await host.runtime.dispatch('document.status', { id: await activeDocument() });
  assert.equal(status.dirty, false);
  await reopenSavedOffice(name, cell('C3'));
  assert.equal(await size(), before);
  assert.equal((await readPaint('B2')).text, formats(original).get('B2').displayValue);
  assert.equal((await readPaint('D2')).text, formats(original).get('D2').displayValue);
  assert.deepEqual(await readPaint('C2'), { text:'#DIV/0!', display:'error' });
  await shot('xlsx-50-native-column-width-reopened');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'xlsx-50-widths-roundtrip.xlsx'));
  passed('XLSX-R045');
}
