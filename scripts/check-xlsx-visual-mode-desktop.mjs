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

const filename = 'xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxVisualModeFixtures = [filename];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula > input:first-child';
const bar = '.worksheet-formula-input';
const inCell = grid+'.worksheet-editing .worksheet-cell-input';
const scroller = grid+' [data-active-pane] .worksheet-scroll';
const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';

export async function checkXlsxVisualMode({ activeDocument,call,evaluate,gridValue,hit,host,mouseClick,openOffice,pressEnter,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until }) {
  const primary = process.platform==='darwin' ? 4 : 2;
  const key = async (key,code,modifiers=0)=>{
    const event = {key,code:key.length===1?'Key'+key.toUpperCase():key,windowsVirtualKeyCode:code,modifiers};
    await call('Input.dispatchKeyEvent',{...event,type:'keyDown'});
    await call('Input.dispatchKeyEvent',{...event,type:'keyUp'});
  };
  const wait = (selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const choose = async ref=>{
    await pressEnter(name,ref);
    await wait(cell(ref)+'.worksheet-active-cell',ref+' is active');
  };
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const native = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
    rowStart:4,rowCount:2,columnStart:4,columnCount:1})).content.rows.map(row=>row.cells[0]);
  const file = join(project,filename);
  const original = readFileSync(file);
  await resize(1550,940);
  await openOffice(filename,grid);
  await choose('D82');
  const scroll = await until(()=>evaluate(ui(scroller)+'?.scrollTop || 0'),'the active pane has scrolled to D82');
  const id = await activeDocument();
  await hit('enable editing at the current worksheet address','button.document-mode[aria-label="编辑"]');
  await wait('.worksheet-formula-editing','the editable grid opens on the same document');
  await wait(cell('D82')+'.worksheet-active-cell','mode switch preserves the marked address');
  assert.equal(await activeDocument(),id);
  assert.equal(await evaluate(ui(scroller)+'.scrollTop'),scroll);
  await choose('D4');
  const base = await status(), originalCells = await native();
  await mouseClick(cell('D4'));
  await call('Input.insertText',{text:'=SUM('});
  await wait(inCell,'the source formula is being entered');
  await key('s',83,primary);
  await wait(inCell+'[aria-invalid="true"]','saving an incomplete formula shows its syntax state');
  assert.equal((await status()).revision,base.revision);
  assert.deepEqual(readFileSync(file),original);
  await hit('attempt to enter reader while the draft needs correction','button.document-mode[aria-label="只读"]');
  await until(()=>evaluate(`(() => {
    const input=${ui(inCell)}, functions=${ui(name)};
    return input?.value==="=SUM(" && input.dataset.cell==="D4" && input===document.activeElement
      && input.getAttribute('aria-invalid')==="true" && functions.readOnly && functions.getAttribute('aria-description')==="D4";
  })()`),'the incomplete formula stays focused in its source cell while the name box lists functions');
  assert.equal((await status()).mode,'edit');
  await shot('xlsx-visual-048-incomplete-formula-held');
  await call('Input.insertText',{text:'D5,D6)'});
  await until(()=>evaluate(ui(bar)+'?.value === "=SUM(D5,D6)"'),'valid completion uses the same formula text');
  await key('Enter',13);
  await gridValue('Readings','D4','89');
  await wait(cell('D5')+'.worksheet-active-cell','the accepted formula then navigates to D5');
  const result = await native();
  assert.equal((await status()).cursor,base.cursor+1);
  assert.deepEqual([result[0].formulaBarValue,result[0].style,result[1]],['=SUM(D5,D6)',originalCells[0].style,originalCells[1]]);
  await hit('undo the completed formula','button[aria-label="撤销"]:not(:disabled)');
  await gridValue('Readings','D4','43');
  assert.deepEqual(await native(),originalCells);
  await hit('redo only the completed expression','button[aria-label="重做"]:not(:disabled)');
  await gridValue('Readings','D4','89');
  await hit('show the reader for the pending saved changes','button.document-mode[aria-label="只读"]');
  await wait('.worksheet-formula:not(.worksheet-formula-editing)','the workbook enters read mode after the expression is valid');
  assert.equal(await activeDocument(),id);
  await wait(cell('D5')+'.worksheet-active-cell','the reader keeps the current activity');
  await mouseClick(cell('D5'));
  await key('c',67,primary);
  await until(()=>evaluate('navigator.clipboard.readText().then(value=>value === "44")'),'reader copy uses the selected native value');
  await gridValue('Readings','D4','89');
  await hit('resume editing the pending changes','button.document-mode[aria-label="编辑"]');
  await wait('.worksheet-formula-editing','editing is restored in the original workbook');
  assert.equal((await status()).dirty,true);
  await saveDocument();
  await reopenSavedOffice(filename,grid);
  await gridValue('Readings','D4','89');
  assert.deepEqual(await native(),result);
  if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'xlsx-visual-048-valid-formula-reopened.xlsx'));
  await toggleMax(false);
  console.log('XLSX-048 XLSX-UI-037 XLSX-UI-039: an incomplete formula survives save and mode switches, and native mode, copy, history and reopening keep the effective sheet state.');
}
