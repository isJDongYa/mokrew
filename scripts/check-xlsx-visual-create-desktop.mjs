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
import { copyFileSync, existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const xlsxVisualCreateFixtures = [];
const file = 'XLSX visual first workbook.xlsx';
const grid = '.worksheet-grid:not([hidden])';
const tree = '.file-list[aria-label]';
const form = '.form-popover';
const tab = name => '.worksheet-tab[aria-label=' + JSON.stringify(name) + ']';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const action = name => '.office-quick-actions button[aria-label=' + JSON.stringify(name) + ']';

export async function checkXlsxVisualCreate({activeDocument, call, evaluate, hit, host, mouseClick, project,
  reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf}) {
  const path = join(project, file);
  const wait = (selector, caption) => until(() => evaluate('Boolean(' + ui(selector) + ')'), caption);
  const visible = (ref, content) => until(() => evaluate(ui(cell(ref)) + '?.textContent.trim() === ' + JSON.stringify(content)), ref + ' shows ' + content);
  const active = ref => wait(cell(ref) + '.worksheet-active-cell', ref + ' is the activity destination');
  const key = async (key, windowsVirtualKeyCode, modifiers = 0) => {
    const params = { key, code:key.length === 1 ? 'Key' + key.toUpperCase() : key, windowsVirtualKeyCode, modifiers };
    await call('Input.dispatchKeyEvent',{type:'keyDown',...params});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...params});
  };
  const type = text => call('Input.insertText',{text});
  const view = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'grid', sheet: 'workbook:sheet:1', rowStart: 1, rowCount: 3, columnStart: 1, columnCount: 3,
  })).content.rows.flatMap(row => row.cells);
  const workbook = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.workbook;
  async function createDialog() {
    await wait(tree,'the workspace file tree is visible');
    const point = await evaluate('(() => { const box = '+ui(tree)+'.getBoundingClientRect(); return { x:box.left+18, y:box.bottom-12 } })()');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'right',clickCount:1});
    await hit('create an empty Excel workbook from the workspace tree','[role=menuitem][aria-label="新建 Excel 工作簿"]');
    await wait(form+' input','the native create workbook form is open');
  }
  const submit = () => mouseClick(form+' button[type=submit]');
  const setName = () => valueOf(form+' input',file.replace(/\.xlsx$/u,''));
  await resize(1620,1000);
  assert.equal(existsSync(path), false);
  await createDialog();
  await setName();
  await key('Escape',27);
  await until(() => evaluate('!'+ui(form)), 'cancelling the file tree dialog leaves it closed');
  assert.equal(existsSync(path),false);
  await createDialog();
  await setName();
  await submit();
  await until(() => existsSync(path),'create a real blank XLSX in the test workspace');
  await wait('.tab[data-active=true] button[aria-label='+JSON.stringify(file)+']','the file tree opened the new workbook');
  await visible('A1','');
  const blankParts = unzipSync(readFileSync(path));
  assert.ok(Object.keys(blankParts).includes('xl/worksheets/sheet1.xml'));
  await toggleMax(true);
  if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) {
    await hit('open native sheet editing','button.document-mode[aria-label="编辑"]');
  }
  await wait('.worksheet-formula-editing','the first worksheet is editable');
  await visible('A1','');
  await mouseClick(cell('A1'));
  const primary = process.platform === 'darwin' ? 4 : 2;
  await key('a',65,primary);
  await until(() => evaluate(ui('.worksheet-formula-editing > input:first-child')+'?.value === "A1:XFD1048576"'),
    'select all on an empty workbook chooses the logical worksheet');
  await key('Home',36,primary);
  await active('A1');
  await key('ArrowRight',39,primary);
  await active('XFD1');
  await key('Home',36,primary);
  await active('A1');
  await type('Gate intake');
  await key('Tab',9);
  await active('B1');
  await type('42');
  await key('Tab',9);
  await active('C1');
  await type('=B1*2');
  await key('Enter',13);
  await active('C2');
  await visible('A1','Gate intake');
  await visible('B1','42');
  await visible('C1','84');
  const readRow = async () => (await view()).filter(({ref}) => ['A1','B1','C1'].includes(ref))
    .map(item => [item.ref,String(item.value),item.textKind,item.formula]);
  const expected = [['A1','Gate intake','text',undefined],['B1','42','number',undefined],['C1','84','number','B1*2']];
  assert.deepEqual(await readRow(),expected);
  await hit('undo adding the first formula',action('撤销'));
  await visible('C1','');
  await hit('redo adding the first formula',action('重做'));
  await visible('C1','84');
  await active('C2');
  await evaluate(ui('.worksheet-new-tab')+'.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true}))');
  await wait(form+' input','the new worksheet name can be entered');
  assert.equal(await evaluate(ui(form+' input')+'.value'),'Sheet2');
  await valueOf(form+' input','Release notes');
  await submit();
  await wait(tab('Release notes')+'[aria-selected="true"]','the new worksheet is selected at creation');
  await active('A1');
  await hit('undo adding the second worksheet',action('撤销')+':not(:disabled)');
  await until(() => evaluate('!'+ui(tab('Release notes'))),'undo removes the new worksheet');
  await active('C2');
  await hit('redo adding the second worksheet',action('重做')+':not(:disabled)');
  await wait(tab('Release notes')+'[aria-selected="true"]','redo restores and activates the second worksheet');
  await active('A1');
  await mouseClick(tab('Sheet1'));
  await active('C2');
  await visible('C1','84');
  await shot('xlsx-visual-104-created-file-and-second-sheet');
  await saveDocument();
  const saved = readFileSync(path);
  await reopenSavedOffice(file,grid);
  await active('C2');
  await visible('A1','Gate intake');
  await visible('B1','42');
  await visible('C1','84');
  assert.deepEqual(await readRow(),expected);
  assert.deepEqual((await workbook()).sheets.map(sheet => sheet.name),['Sheet1','Release notes']);
  await toggleMax(false);
  await createDialog();
  await setName();
  await submit();
  await until(() => evaluate('/已存在|exists/iu.test(document.querySelector("#notice").textContent)'),
    'the create dialog rejects existing file names');
  assert.deepEqual(readFileSync(path),saved);
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-104-created-native-reopened.xlsx'));
  console.log('XLSX-104: file-tree creation/cancellation, direct typed text/number/formula, new tab, history, duplicate protection and file reopen checked.');
}
