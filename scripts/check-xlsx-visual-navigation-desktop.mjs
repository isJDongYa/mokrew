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

const frozen = 'xlsx-06-frozen-panes-merged-grid.xlsx';
const hidden = 'xlsx-57-localized-selection-conversions.xlsx';
const formulas = 'xlsx-27-text-layout-and-auto-fit.xlsx';
const filtered = 'xlsx-57-retention-fill-series.xlsx';
export const xlsxVisualNavigationFixtures = [frozen, hidden, formulas, filtered];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const bar = '.worksheet-formula-editing > .worksheet-formula-input';
const corner = grid + ' .worksheet-corner:not([hidden])';
const active = grid + ' td.worksheet-active-cell';
const scroller = grid + ' .worksheet-scroll';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const heading = (axis,index) => grid + ' [data-axis=' + JSON.stringify(axis) + '][data-index=' + JSON.stringify(String(index)) + ']';
const shortcuts = { a:65, ' ':32, Home:36, End:35, ArrowUp:38, ArrowDown:40, ArrowLeft:37, ArrowRight:39, PageUp:33, PageDown:34, F2:113, Escape:27, Delete:46 };

export async function checkXlsxVisualNavigation({ activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice,
  pressEnter, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until }) {
  const primary = process.platform === 'darwin' ? 4 : 2;
  const shift = 8;
  const status = async () => host.runtime.dispatch('document.status', { id:await activeDocument() });
  const wait = (selector, caption) => until(() => evaluate('Boolean(' + ui(selector) + ')'), caption);
  const address = ref => wait(active + '[data-cell=' + JSON.stringify(ref) + ']', ref + ' is the active point');
  const range = ref => until(() => evaluate(ui(name) + '?.value === ' + JSON.stringify(ref)), 'the name box shows ' + ref);
  const choose = async ref => { await pressEnter(name, ref); await address(ref) };
  const original = async file => {
    await openOffice(file,grid);
    if (!await evaluate('Boolean(' + ui(name) + ')')) await hit('enter worksheet editing','.document-mode[aria-label="编辑"]');
    await wait(name, 'the editable name box is visible');
    return { bytes:readFileSync(join(project, file)), revision:(await status()).revision };
  };
  const unchanged = async (file, before) => {
    assert.equal((await status()).revision,before.revision);
    assert.deepEqual(readFileSync(join(project,file)),before.bytes);
  };
  const key = async (key, modifiers = 0) => {
    const params = { key, code:key === ' ' ? 'Space' : key.length === 1 ? 'Key' + key.toUpperCase() : key, modifiers,
      windowsVirtualKeyCode:shortcuts[key] };
    await call('Input.dispatchKeyEvent',{type:'keyDown',...params});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...params});
  };
  const clickShift = async selector => {
    const point = await mousePoint(selector);
    await call('Input.dispatchMouseEvent',{type:'mousePressed', ...point, button:'left', buttons:1, clickCount:1, modifiers:shift});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased', ...point, button:'left', clickCount:1, modifiers:shift});
  };
  const dragHeading = async (from,to) => {
    const start = await mousePoint(from), end = await mousePoint(to);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',buttons:0,clickCount:1});
  };
  const colorAt = selector => evaluate(`getComputedStyle(${ui(selector)}).backgroundColor`);
  const headingCursor = async selector => {
    const { x, y } = await mousePoint(selector);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y,button:'none',buttons:0});
    return evaluate(`getComputedStyle(document.elementFromPoint(${x},${y})).cursor`);
  };

  await resize(1520, 920);
  const frozenBefore = await original(frozen);
  await choose('D4');
  await key('ArrowRight',shift);
  await range('D4:E4');
  await address('D4');
  await key('ArrowLeft',shift);
  await range('D4');
  await key('ArrowLeft',shift);
  await range('C4:D4');
  await address('D4');
  await clickShift(cell('F6'));
  await range('D4');
  assert.equal(await evaluate(ui(name)+'.getAttribute("aria-description")'),'D4:F6');
  assert.deepEqual(await evaluate(`[...${ui(grid)}.querySelectorAll('td[aria-selected=true]')].map(td=>td.dataset.cell).sort()`),
    ['D4','D5','D6','E4','E5','E6','F4','F5','F6']);
  await address('D4');
  await shot('xlsx-visual-018-reversed-and-shift-click');

  await choose('D4');
  await key('a',primary);
  await range('A3:G37');
  await address('D4');
  await key('a',primary);
  await range('A1:XFD1048576');
  assert.ok(await evaluate('document.querySelectorAll('+JSON.stringify(grid+' td[data-cell]')+').length < 10000'));
  await choose('D4');
  await mouseClick(corner);
  await range('A1');
  await address('A1');
  assert.equal(await evaluate(ui(name)+'.getAttribute("aria-description")'),'A1:XFD1048576');
  assert.equal(await evaluate(ui(corner)+'.getAttribute("aria-pressed")'),'true');
  await shot('xlsx-visual-022-logical-whole-sheet');
  await mouseClick(cell('E4'));
  await address('E4');
  const editor=grid+'.worksheet-editing .worksheet-cell-input';
  await evaluate(`window.xlsxNavigationKeys = [];
    document.addEventListener('keydown',event => window.xlsxNavigationKeys.push({
      key:event.key, target:event.target.className, composing:event.isComposing, state:${ui(grid)}.dataset.entryMode,
    }),true)`);
  await key('F2');
  try {
    await wait(editor,'F2 opens the in-cell input');
  } catch (error) {
    const diagnostic = await evaluate(`({
      keys:window.xlsxNavigationKeys, focused:document.activeElement.className, readOnly:${ui(bar)}.readOnly,
      state:${ui(grid)}.dataset.entryMode, notice:document.querySelector('#notice').textContent,
    })`);
    throw new Error(error.message + ' ' + JSON.stringify(diagnostic),{ cause:error });
  }
  await key('a',primary);
  await until(() => evaluate(ui(editor)+'?.selectionStart === 0 && '+ui(editor)+'.selectionEnd === '+ui(editor)+'.value.length'),
    'select all applies to the F2 text editor');
  await range('E4');
  const viewing = await evaluate(ui(scroller)+'.scrollTop');
  await key('PageDown');
  await address('E4');
  assert.equal(await evaluate(ui(scroller)+'.scrollTop'),viewing);
  await mouseClick(bar);
  await key('a',primary);
  assert.ok(await evaluate(ui(bar)+'.selectionStart === 0 && '+ui(bar)+'.selectionEnd === '+ui(bar)+'.value.length'));
  await key('Escape');

  await choose('D4');
  await wait(cell('B2'), 'the frozen row heading is painted');
  const pinned = await evaluate(ui(cell('B2'))+'.getBoundingClientRect().top');
  await key('PageDown');
  await until(() => evaluate(`(() => {
    const reference = ${ui(active)}?.dataset.cell ?? '';
    return ${ui(scroller)}.scrollTop > 200 && reference.startsWith('D') && Number(reference.slice(1)) >= 20;
  })()`),
    'PageDown advances a viewport and preserves the active column');
  assert.equal(await evaluate(ui(cell('B2'))+'.getBoundingClientRect().top'),pinned);
  await shot('xlsx-visual-025-page-down-frozen-row');
  await key('PageUp');
  await address('D4');
  assert.equal(await evaluate(ui(scroller)+'.scrollTop'),0);
  await key('PageDown',shift);
  const last = await until(async () => {
    const ref = await evaluate(ui(name)+'.value');
    return /^D4:D\d+$/u.test(ref) && Number(ref.split(':')[1].slice(1)) >= 20 ? ref : false;
  },'Shift extends selection to the next visible page');
  await wait(cell(last.split(':')[1])+'[aria-selected="true"]','the extended range ends at a visible selected cell');
  await key('PageUp',shift);
  await range('D4');
  await address('D4');
  await key('Home');
  await address('A4');
  await key('End',primary);
  await address('G45');
  await key('Home',primary);
  await address('A1');
  await unchanged(frozen,frozenBefore);

  await toggleMax(false);
  const hiddenBefore = await original(hidden);
  await choose('A3');
  await key('ArrowDown',primary);
  await address('A5');
  await key('ArrowDown',primary | shift);
  await range('A5:A8');
  await address('A5');
  await key('ArrowDown',primary);
  await address('A8');
  await key('ArrowDown',primary);
  await address('A10');
  const row = index => heading('row',index);
  const column = index => heading('column',index);
  const selectedHeading = selector => wait(selector+'[data-selected-heading]','the complete heading is marked as selected');
  const selectedAxis = async (ref, first) => {
    await range(first);
    await address(first);
    assert.equal(await evaluate(ui(name)+'.getAttribute("aria-description")'),ref);
  };
  await choose('B5');
  await mouseClick(row(5));
  await selectedAxis('A5:XFD5','A5');
  await selectedHeading(row(5));
  assert.notEqual(await colorAt(row(5)),await colorAt(row(6)));
  assert.equal(await headingCursor(row(6)),'e-resize');
  const rowEdge = row(6)+' > .worksheet-heading-resize';
  assert.equal(await headingCursor(rowEdge),'row-resize');
  await mouseClick(rowEdge);
  await selectedAxis('A5:XFD5','A5');
  await dragHeading(row(5),row(7));
  await selectedAxis('A5:XFD7','A5');
  for (const index of [5,6,7]) await selectedHeading(row(index));
  await shot('xlsx-visual-020-row-heading-drag');
  await dragHeading(row(5),row(3));
  await selectedAxis('A3:XFD5','A5');
  assert.equal(await evaluate('Boolean('+ui(row(4))+')'),false);
  await selectedHeading(row(3));
  await key(' ',shift);
  await selectedAxis('A5:XFD5','A5');
  await choose('C5');
  await key(' ',primary);
  await selectedAxis('C1:C1048576','C1');
  await selectedHeading(column(3));
  await dragHeading(column(3),column(1));
  await selectedAxis('A1:C1048576','C1');
  for (const index of [1,2,3]) await selectedHeading(column(index));
  await shot('xlsx-visual-021-column-heading-drag');
  assert.equal(await headingCursor(column(3)),'s-resize');
  assert.equal(await headingCursor(column(3)+' > .worksheet-heading-resize'),'col-resize');
  await mouseClick(column(3)+' > .worksheet-heading-resize');
  await selectedAxis('A1:C1048576','C1');
  await unchanged(hidden,hiddenBefore);

  const native = async () => Object.fromEntries((await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'grid',sheet:'workbook:sheet:1',rowStart:2,rowCount:4,columnStart:1,columnCount:4,
  })).content.rows.flatMap(row => row.cells.map(item=>[item.ref,item])));
  const beforeClear = await native();
  await pressEnter(name,'A2:B3');
  await range('A2');
  await address('A2');
  for (const ref of ['A2','A3','B2','B3']) await wait(cell(ref)+'[aria-selected="true"]',ref+' is selected by the name box');
  const overlapFrom = await mousePoint(cell('B3'));
  const overlapTo = await mousePoint(cell('C5'));
  const mouse = (type,point,buttons) => call('Input.dispatchMouseEvent',{
    type,...point,button:'left',buttons,modifiers:primary,clickCount:1,
  });
  await mouse('mousePressed',overlapFrom,1);
  await mouse('mouseMoved',overlapTo,1);
  await mouse('mouseReleased',overlapTo,0);
  const selected = ref => wait(cell(ref)+'[aria-selected="true"]',ref+' belongs to the union');
  for (const ref of ['A2','A3','B2','B3','C3','B5','C5']) await selected(ref);
  const remove = await mousePoint(cell('B3'));
  await mouse('mousePressed',remove,1);
  await mouse('mouseReleased',remove,0);
  assert.equal(await evaluate(ui(cell('B3'))+'?.hasAttribute("aria-selected")'),false);
  assert.equal(await evaluate(ui(cell('A5'))+'?.hasAttribute("aria-selected")'),false);
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(active)+').length'),1);
  for (const ref of ['A2','A3','B2','C3','B5','C5']) await selected(ref);
  await shot('xlsx-visual-019-overlap-and-deselection');
  const checkpoint = await status();
  const clearedRefs = ['A2','A3','B2','C3','B4','C4','B5','C5'];
  const cleared = async () => {
    const data = await native();
    return clearedRefs.every(ref=>!data[ref]?.occupied) && data.B3?.value === beforeClear.B3.value && data.A5?.value === beforeClear.A5.value;
  };
  const history = label => hit(label,'.office-quick-actions button:not(:disabled)[aria-label='+JSON.stringify(label)+']');
  await key('Delete');
  await until(cleared,'one delete clears the disjoint union and leaves removed and neighboring cells unchanged');
  assert.equal((await status()).cursor,checkpoint.cursor + 1);
  await history('撤销');
  await until(async () => (await native()).B2?.value === beforeClear.B2.value,'undo restores the entire disjoint clear');
  assert.deepEqual(await native(),beforeClear);
  await history('重做');
  await until(cleared,'redo clears the same members');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,hidden),join(savedChecklistSamples,'xlsx-visual-019-disjoint-clear-reopened.xlsx'));
  await reopenSavedOffice(hidden,grid);
  await until(cleared,'the union clear and untouched members survive reopening');

  await toggleMax(false);
  const formulaBefore = await original(formulas);
  await choose('B7');
  await key('ArrowRight',primary);
  await address('C7');
  assert.equal(await evaluate(ui(bar)+'.value'),'=""');
  await key('ArrowRight',primary);
  await address('E7');
  await unchanged(formulas,formulaBefore);

  await toggleMax(false);
  const filterBefore = await original(filtered);
  await mouseClick('.worksheet-tab[aria-label="Visible service only"]');
  const filter = cell('C1')+' .worksheet-filter-button';
  await wait(filter,'the authored filter control is ready');
  await choose('C5');
  await mouseClick(column(3));
  await selectedAxis('C1:C1048576','C1');
  await mouseClick(filter);
  await wait('.worksheet-filter-picker','the filter button opens its own picker');
  await address('C1');
  await selectedAxis('C1:C1048576','C1');
  await shot('xlsx-visual-021-filter-button-keeps-column');
  await key('Escape');
  await until(()=>evaluate('!'+ui('.worksheet-filter-picker')),'Escape dismisses only the filter picker');
  await unchanged(filtered,filterBefore);
  console.log('XLSX-018 XLSX-019 XLSX-020 XLSX-021 XLSX-022 XLSX-024 XLSX-025: axis click/drag/keyboard, filter and resize hit zones, extended and disjoint selection, whole sheet, paging and data edges checked.');
}
