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
import { unzipSync } from 'fflate';

const fixture = 'xlsx-08-date-system-value-types.xlsx';
export const xlsxVisualTypesFixtures = [fixture];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const editor = grid+'.worksheet-editing .worksheet-cell-input';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const action = title => '[role=menuitem][aria-label=' + JSON.stringify(title) + ']';
const history = label => '.office-quick-actions button:not(:disabled)[aria-label=' + JSON.stringify(label) + ']';

export async function checkXlsxVisualTypes({ activeDocument, call, evaluate, hit, host, mouseClick, openOffice, pressEnter,
  project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until }) {
  const path = join(project,fixture);
  const original = unzipSync(readFileSync(path));
  const wait = (selector, detail) => until(() => evaluate('Boolean('+ui(selector)+')'),detail);
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const rendered = async () => {
    const { revision } = await status();
    await until(() => evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(String(revision))),
      'the grid is at workbook revision '+revision);
  };
  const read = async () => Object.fromEntries((await host.runtime.dispatch('document.preview',{
    id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',rowStart:4,rowCount:9,columnStart:1,columnCount:5,
  })).content.rows.flatMap(row => row.cells.map(item => [item.ref,item])));
  const visible = (ref, expected) => until(() => evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(expected)),
    ref+' displays '+expected);
  const key = async (key, windowsVirtualKeyCode) => {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode});
  };
  const use = async ref => {
    await rendered();
    await pressEnter(name,ref);
    await wait(cell(ref)+'.worksheet-active-cell',ref+' is ready for input');
  };
  async function check(ref, condition) {
    try {
      await until(async () => condition((await read())[ref]),ref+' has its expected native type and content');
    } catch (error) {
      console.log('Native cell after edit:', ref, (await read())[ref]);
      console.log('Worksheet input:', await evaluate(`({ active: ${ui(name)}?.value, draft: ${ui(editor)}?.value,
        notice: ${ui('#notice')}?.textContent })`));
      throw error;
    }
  }
  const numeric = (type, value, format) => item => item?.textKind === type && Number(item.rawValue) === value
    && (format === undefined || item.style?.numberFormat === format);
  async function write(ref, input, condition) {
    await use(ref);
    const before = (await read())[ref];
    const cursor = (await status()).cursor;
    await call('Input.insertText',{text:input});
    await until(() => evaluate(ui(editor)+'?.value === '+JSON.stringify(input)),ref+' receives '+JSON.stringify(input));
    await key('Enter',13);
    await check(ref,condition);
    assert.equal((await status()).cursor,cursor+1);
    await hit('undo '+ref,history('撤销'));
    await until(async () => JSON.stringify((await read())[ref]) === JSON.stringify(before),ref+' is restored exactly');
    await rendered();
    await hit('redo '+ref,history('重做'));
    await check(ref,condition);
  }

  await resize(1610,970);
  await openOffice(fixture,grid);
  await visible('B4','2025-09-02');
  await hit('enter the native spreadsheet editor','.document-mode[aria-label="编辑"]');
  await wait(name,'editable controls are available');
  const before = await read();
  await wait('.worksheet-date-entry','the worksheet date order control has loaded');
  await mouseClick('.worksheet-date-entry');
  await hit('set day-month-year input order',action('日 / 月 / 年'));
  const date = numeric('number',44441,before.B4.style.numberFormat);
  await write('B4','03/09/2025',item=>date(item) && item.temporal?.kind === 'calendar' && item.temporal.value.day === 3);
  await visible('B4','2025-09-03');
  assert.deepEqual((await read()).B4.style,before.B4.style);
  await use('B4');
  const committed = await status();
  await key('F2',113);
  await wait(editor,'open the existing date without changing its native representation');
  assert.equal(await evaluate(ui(editor)+'.value'),String((await read()).B4.formulaBarValue));
  await key('Enter',13);
  assert.equal((await status()).revision,committed.revision);

  await write('B10','12.5%',numeric('number',0.125,'0.00%'));
  await visible('B10','12.50%');
  await write('C10','1.25E+3',numeric('number',1250));
  await write('D10',"'00123",item=>item?.textKind === 'text' && item.value === '00123');
  await write('E10','FALSE',item=>item?.textKind === 'boolean' && item.value === 'FALSE');
  await write('B11','  ',item=>item?.textKind === 'text' && item.value === '  ');
  await write('C11','=""',item=>item?.formula === '""' && item.value === '');
  await use('E11');
  await hit('show the custom cell format','.document-ribbon button[aria-label="自定义格式"]');
  const format = '.form-popover input[aria-label="格式代码"]';
  await wait(format,'the native format editor is open');
  await evaluate(`(() => {
    const target = ${ui(format)};
    target.value = '¥#,##0.00';
    target.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  await hit('apply the currency format after a valid preview','.form-popover button[type=submit]:not(:disabled)');
  await check('E11',item=>item?.style?.numberFormat === '¥#,##0.00');
  await write('E11','¥1,234.50',numeric('number',1234.5,'¥#,##0.00'));
  await visible('E11','¥1,234.50');
  const edited = await read();
  for (const ref of ['A4','B5','B6','B7','B8','C8','B9']) assert.deepEqual(edited[ref],before[ref]);
  await shot('xlsx-visual-106-raw-types-before-save');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(saved['xl/worksheets/sheet2.xml'], original['xl/worksheets/sheet2.xml']);
  const xml = Buffer.from(saved['xl/worksheets/sheet1.xml']).toString().replace(/(<\/?)[\w.-]+:/gu,'$1');
  assert.match(xml, /<c\b(?=[^>]*\br="D10")(?=[^>]*\bt="inlineStr")[^>]*><is><t>00123<\/t><\/is><\/c>/u);
  assert.match(xml, /<c\b(?=[^>]*\br="B11")(?=[^>]*\bt="inlineStr")[^>]*><is><t xml:space="preserve"> {2}<\/t><\/is><\/c>/u);
  assert.match(xml, /<c\b(?=[^>]*\br="C11")(?=[^>]*\bt="str")[^>]*><f>.*?<\/f><v\s*\/?>(?:<\/v>)?<\/c>/u);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-106-native-types-reopened.xlsx'));
  await reopenSavedOffice(fixture,grid);
  await visible('B4','2025-09-03');
  const reopened = await read();
  for (const [ref, item] of Object.entries(edited)) {
    const state = cell => ({ kind:cell.textKind, value:String(cell.value ?? ''), input:cell.formulaBarValue,
      raw:cell.textKind !== 'text' ? cell.rawValue : undefined, formula:cell.formula, style:cell.style, temporal:cell.temporal });
    assert.deepEqual(state(reopened[ref]),state(item),ref+' preserves its type, formula, displayed value and formatting');
    if (!['B10','E11'].includes(ref)) assert.equal(reopened[ref].styleId,item.styleId,ref+' retains its original style index');
  }
  await shot('xlsx-visual-106-native-types-reopened');
  console.log('XLSX-106: date base and order, percentages, exponent, currency, explicit text, Booleans, spaces and empty formula result verified.');
}
