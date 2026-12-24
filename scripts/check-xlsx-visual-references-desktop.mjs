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

const filename = 'xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxVisualReferenceFixtures = [filename];
const grid = '.worksheet-grid:not([hidden])';
const bar = '.worksheet-formula-editing > .worksheet-formula-input';
const nameBox = '.worksheet-formula-editing > input:first-child';
const mirror = '.worksheet-formula-reference-text:not([hidden])';
const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';

export function checkXlsxFormulaAdjustments(context) {
  return checkXlsxVisualReferences(context,true);
}

export async function checkXlsxVisualReferences({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,pressEnter,
  resize,shot,toggleMax,ui,until,mousePoint,gridValue,saveDocument,reopenSavedOffice,project,savedChecklistSamples},adjust=false) {
  const primary = process.platform==='darwin' ? 4 : 2;
  const key = async (key,code,modifiers=0)=>{
    const event = {key,code:key==='a'?'KeyA':key,windowsVirtualKeyCode:code,modifiers};
    await call('Input.dispatchKeyEvent',{...event,type:'keyDown'});
    await call('Input.dispatchKeyEvent',{...event,type:'keyUp'});
  };
  const state = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const exists = selector=>evaluate('Boolean('+ui(selector)+')');
  const caretAt = (first,last=first)=>evaluate(ui(bar)+'.setSelectionRange('+first+','+last+')');
  const marks = ()=>evaluate(`Array.from(${ui(mirror)}?.querySelectorAll('[data-sheet-reference-color]') ?? [],
    node=>[node.textContent,Number(node.dataset.sheetReferenceColor)])`);
  const terms = ['B4:D6','C5:E7','B4:D6','$B$4:$D$6','G5','H5','I5','J5','K5','L5','M5','N5'];
  const expression = '=SUM('+terms.join(',')+')+N("'+'scroll '.repeat(64)+'")';
  const expected = terms.map((term,i)=>[term,[0,1,0,0,2,3,4,5,6,7,0,1][i]]);
  await resize(1500,920);
  await openOffice(filename,grid);
  await hit('edit the frozen readings worksheet','button.document-mode[aria-label="编辑"]');
  await until(()=>exists(nameBox),'the formula bar and name box are editable');
  await pressEnter(nameBox,'D4');
  await until(()=>exists(cell('D4')+'.worksheet-active-cell'),'the source cell is in the viewport');
  const original = await state();
  await mouseClick(bar);
  await key('a',65,primary);
  await call('Input.insertText',{text:expression});
  await until(()=>exists(mirror),'repeated and overlapping reference tokens are colored');
  assert.deepEqual(await marks(),expected);
  const overlap = cell('D5');
  const second = expression.indexOf(terms[1]);
  await caretAt(second+2);
  await until(()=>exists(overlap+'[data-active-reference][data-sheet-reference-color="1"]'),
    'the selected second token owns the overlap');
  assert.equal(await evaluate(ui(overlap+' .worksheet-secondary-reference[data-sheet-reference-color="0"]')+'?.style.borderRightWidth'),'2px');
  await caretAt(expression.indexOf(terms[0])+2);
  await until(()=>exists(overlap+'[data-active-reference][data-sheet-reference-color="0"]'),
    'choosing the first token swaps overlap priority');
  assert.equal(await evaluate(ui(overlap+' .worksheet-secondary-reference[data-sheet-reference-color="1"]')+'?.style.borderTopWidth'),'2px');
  for (const appearance of ['dark','light']) {
    await host.runtime.dispatch('settings.set',{values:{appearance:{theme:appearance}}});
    await until(()=>evaluate('document.documentElement.dataset.theme === '+JSON.stringify(appearance)),appearance+' chrome updates immediately');
    assert.deepEqual(await marks(),expected);
    assert.equal(await evaluate(ui(nameBox)+'.value'),'SUM');
    assert.equal(await evaluate(ui(nameBox)+'.readOnly'),true);
    assert.ok(await exists(cell('D4')+'.worksheet-active-cell'));
    assert.ok(await exists(overlap+'[data-active-reference][data-sheet-reference-color="0"]'));
    await shot('xlsx-visual-041-overlapping-references-'+appearance);
  }
  await evaluate(ui(bar)+'.scrollLeft='+ui(bar)+'.scrollWidth');
  await until(()=>evaluate(`${ui(bar)}.scrollLeft > 600 && Math.abs(new DOMMatrix(getComputedStyle(${ui(mirror+' > span')}).transform).m41 + ${ui(bar)}.scrollLeft)<1`),
    'horizontal scrolling updates the mirror position to the real textarea scroll');
  assert.deepEqual(await marks(),expected);
  assert.equal(await evaluate(ui(bar)+'.value'),expression);
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(mirror)+' && !'+ui(grid+' [data-sheet-reference-color]')),'Escape removes all formula reference markings');
  assert.equal((await state()).revision,original.revision);
  assert.equal(await evaluate(ui(nameBox)+'.value'),'D4');
  if (adjust) {
    const formula = expected=>until(()=>evaluate(ui(bar)+'?.value === '+JSON.stringify(expected)),expected+' remains in the actual draft control');
    const read = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
      sheet:'workbook:sheet:1',rowStart:4,rowCount:2,columnStart:4,columnCount:1})).content.rows.map(row=>row.cells[0]);
    const startFormula = async value=>{
      await mouseClick(bar);
      await key('a',65,primary);
      await call('Input.insertText',{text:value});
      await formula(value);
    };
    const send = (type,point,buttons)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount:1});
    const drag = async (selector,to,expected,cancel=false)=>{
      const from = await until(()=>mousePoint(selector),'the formula drag control is reachable');
      const dest = await mousePoint(cell(to));
      await send('mousePressed',from,1);
      await send('mouseMoved',dest,1);
      await formula(expected);
      if(cancel) await key('Escape',27);
      await send('mouseReleased',dest,0);
    };
    const previous = await read();
    await startFormula('=SUM(');
    await drag(cell('B2'),'A5','=SUM(A2:B5');
    await formula('=SUM(A2:B5');
    await until(()=>exists(cell('A2')+'[data-formula-point]'),'the reference crosses both frozen edges');
    await key('Escape',27);
    await key('Escape',27);
    assert.deepEqual(await read(),previous);
    await startFormula('=SUM(');
    await drag(cell('D12'),'D16','=SUM(D12:D16');
    assert.equal(await exists(cell('D13')),false);
    assert.equal(await exists(cell('D14')),false);
    assert.equal(await exists(cell('D15')),false);
    await until(()=>exists(cell('D16')+'[data-formula-point]'),'the visible end has the original logical row after hidden rows');
    await key('Escape',27);
    await key('Escape',27);

    const base = '=SUM($B4:D$6,C5:E7)';
    const moved = '=SUM($C5:E$7,C5:E7)';
    const resized = '=SUM($C5:B$4,C5:E7)';
    await startFormula(base);
    await caretAt(8);
    const edge = cell('B4')+' .worksheet-reference-edge[data-edge="top"]';
    await until(()=>exists(edge),'the first selected reference exposes a distinct move edge');
    assert.equal(await evaluate('getComputedStyle('+ui(edge)+').cursor'),'move');
    await drag(edge,'C5',moved,true);
    await formula(base);
    assert.deepEqual(await read(),previous);
    await drag(edge,'C5',moved);
    await formula(moved);
    await shot('xlsx-visual-043-reference-moved');
    const grip = cell('E7')+' .worksheet-reference-grip[data-vertical="end"][data-horizontal="end"]';
    await until(()=>exists(grip),'the currently selected token exposes the priority resize corner');
    assert.equal(await evaluate('getComputedStyle('+ui(grip)+').cursor'),'nwse-resize');
    await drag(grip,'B4',resized);
    await formula(resized);
    assert.deepEqual(await read(),previous);
    await shot('xlsx-visual-044-reversed-formula-reference');
    await key('Enter',13);
    await gridValue('Readings','D4','135');
    const after = await read();
    assert.equal((await state()).cursor,original.cursor+1);
    assert.deepEqual([after[0].formulaBarValue,after[0].style,after[0].textKind,after[1]],
      [resized,previous[0].style,'number',previous[1]]);
    await hit('undo the formula reference changes','button[aria-label="撤销"]:not(:disabled)');
    await gridValue('Readings','D4','43');
    assert.deepEqual(await read(),previous);
    await hit('redo the adjusted formula','button[aria-label="重做"]:not(:disabled)');
    await gridValue('Readings','D4','135');
    await saveDocument();
    await reopenSavedOffice(filename,grid);
    await gridValue('Readings','D4','135');
    assert.deepEqual(await read(),after);
    if (savedChecklistSamples) copyFileSync(join(project,filename),join(savedChecklistSamples,'xlsx-visual-044-adjusted-reference-reopened.xlsx'));
    console.log('XLSX-042 XLSX-043 XLSX-044: frozen pointing, moving and reverse resizing of the current token, preserved absolute flags, cancellation, undo/redo and reopened values checked.');
  }
  await toggleMax(false);
  console.log('XLSX-041: repeated and absolute references, active overlapping outlines, palette cycling, both themes, horizontal scroll and cancellation checked.');
}
