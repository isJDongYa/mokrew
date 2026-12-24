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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const filename = 'xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxVisualGestureFixtures = [filename];

export async function checkXlsxVisualGestures({ activeDocument, call, evaluate, hit, host, mousePoint, openOffice,
  pressEnter, project, resize, shot, toggleMax, ui, until }) {
  const grid = '.worksheet-grid:not([hidden])';
  const field = '.worksheet-formula-editing > input:first-child';
  const scroller = grid+' .worksheet-scroll';
  const editor = grid+'.worksheet-editing .worksheet-cell-input';
  const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
  const preview = grid+' td[data-fill-preview]';
  const wait = (selector,detail) => until(()=>evaluate('Boolean('+ui(selector)+')'),detail);
  const selected = range => until(()=>evaluate(ui(field)+'?.value === '+JSON.stringify(range)),range+' remains the logical selection');
  const typedSelection = async range => {
    const [first,last] = range.split(':');
    await selected(first);
    await wait(cell(first)+'.worksheet-active-cell',first+' is the active cell of '+range);
    if (last) await wait(cell(last)+'[aria-selected="true"]',last+' remains in the selection');
  };
  const select = async range => {
    await pressEnter(field,range);
    await typedSelection(range);
  };
  const scroll = () => evaluate(ui(scroller)+'.scrollTop');
  const fixed = () => evaluate(ui(cell('B2'))+'.getBoundingClientRect().top');
  const baseline = async () => {
    await evaluate(ui(scroller)+'.scrollTop=0');
    await until(()=>evaluate(ui(scroller)+'.scrollTop===0'),'the active pane is back at its initial row');
  };
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const revision = async () => (await status()).revision;
  const escape = async () => {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  };
  const down = point => call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
  const move = point => call('Input.dispatchMouseEvent',{type:'mouseMoved',...point,button:'left',buttons:1});
  const up = point => call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',buttons:0,clickCount:1});
  const edge = async ref => {
    await wait(cell(ref),ref+' is painted in the current viewport');
    const {x} = await mousePoint(cell(ref));
    return {x,y:await evaluate(ui(scroller)+'.getBoundingClientRect().bottom-9')};
  };
  const settled = async () => {
    const offset = await scroll();
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>requestAnimationFrame(resolve))))');
    assert.equal(await scroll(),offset,'no animation frame scrolls after completing or cancelling the gesture');
    assert.equal(await revision(),original);
  };

  await resize(1600,990);
  await openOffice(filename,grid);
  await hit('enable the native worksheet editor','.document-mode[aria-label="编辑"]');
  await wait(field,'address field is ready');
  const original = await revision();
  await select('D5');
  await wait(cell('B2'),'the freeze origin is painted');
  const fixedRow = await fixed();
  await wait(grid+' .worksheet-fill-handle:not([hidden])','the fill handle is positioned on the rendered active cell');
  const fill = await mousePoint(grid+' .worksheet-fill-handle:not([hidden])');
  const fillTarget = await edge('D5');
  await down(fill);
  assert.equal(await evaluate('Boolean('+ui(preview)+')'),false);
  await move(fillTarget);
  await until(async()=>await scroll()>45,'the stationary pointer advances the sheet while dragging the fill handle');
  await wait(preview,'the fill highlights its current logical destination');
  assert.equal(await fixed(),fixedRow);
  await shot('xlsx-visual-ui-011-fill-edge-scroll');
  await escape();
  await up(fillTarget);
  await until(()=>evaluate('!'+ui(preview)),'Escape removes the fill preview');
  await selected('D5');
  await settled();

  await baseline();
  await select('D4:E5');
  await wait(cell('D4'),'the restored viewport renders the original move anchor');
  const moveStart = await evaluate(`(() => {
    const rect=${ui(cell('D4'))}.getBoundingClientRect();
    return {x:rect.left+rect.width/2,y:rect.top+1.5};
  })()`);
  const moveTarget = await edge('D4');
  await down(moveStart);
  assert.equal(await evaluate('Boolean('+ui(grid+'[data-range-dragging]')+')'),false);
  await move(moveTarget);
  await until(async()=>await scroll()>45,'the stationary pointer advances the sheet while moving a selected range');
  await wait(grid+'[data-range-dragging="move"]','the move marks its current logical destination');
  assert.equal(await fixed(),fixedRow);
  await shot('xlsx-visual-ui-011-range-edge-scroll');
  await escape();
  await up(moveTarget);
  await until(()=>evaluate('!'+ui(preview)),'cancelling the move clears the visible destination');
  await selected('D4');
  await settled();

  await baseline();
  await typedSelection('D4:E5');
  await select('D4');
  await call('Input.insertText',{text:'=SUM('});
  await until(()=>evaluate(ui(editor)+'?.value === "=SUM("'),'the source formula remains in D4');
  const formulaTarget = await edge('D5');
  await down(await mousePoint(cell('D5')));
  await move(formulaTarget);
  await until(async()=>await scroll()>45,'the stationary reference pointer scrolls only the movable pane');
  await until(()=>evaluate(`/^=SUM\\(D5:D[1-9][0-9]$/.test(${ui(editor)}?.value)`),'the reference end follows the scrolling window');
  assert.equal(await fixed(),fixedRow);
  await up(formulaTarget);
  await wait(editor,'releasing the reference still leaves the source formula draft open');
  await settled();
  await escape();
  await escape();
  await until(()=>evaluate('!'+ui(editor)),'Escape leaves the unedited source value');
  assert.equal(await revision(),original);
  await baseline();
  await select('E4');
  await wait(cell('D5'),'the cancelled formula range has repainted');
  await evaluate(`window.captureProbe = 0; document.addEventListener('pointerdown',event=>{
    window.captureProbe=event.pointerId;
  },{capture:true,once:true})`);
  const at = await mousePoint(cell('D5'));
  const end = await edge('D5');
  await down(at);
  assert.equal(await evaluate(ui(grid)+'.hasPointerCapture(window.captureProbe)'),false);
  await move(end);
  await until(()=>evaluate(ui(grid)+'.hasPointerCapture(window.captureProbe)'),'selection captures only after the pointer moves past the threshold');
  await until(async()=>await scroll()>45,'the selected range keeps scrolling while capture is held');
  await evaluate(ui(grid)+'.releasePointerCapture(window.captureProbe)');
  await move(end);
  await selected('E4');
  await up(end);
  await settled();
  await shot('xlsx-visual-ui-007-selection-restored-after-lost-capture');
  await baseline();
  await select('D4');
  const handle = grid+' .worksheet-fill-handle';
  await wait(handle+':not([hidden])','the single-cell selection exposes its fill handle');
  assert.equal(await evaluate('getComputedStyle('+ui(handle)+').cursor'),'crosshair');
  await evaluate(ui(scroller)+'.scrollTop=1500');
  await wait(handle+'[hidden]','the offscreen corner cannot receive fill gestures');
  await selected('D4');
  await baseline();
  await wait(handle+':not([hidden])','the same corner appears when the range comes back into view');
  const another = await mousePoint(cell('E6'));
  const modifiers = process.platform==='darwin' ? 4 : 2;
  for (const [type,buttons] of [['mousePressed',1],['mouseReleased',0]]) {
    await call('Input.dispatchMouseEvent',{type,...another,button:'left',buttons,clickCount:1,modifiers});
  }
  for (const ref of ['D4','E6']) await wait(cell(ref)+'[aria-selected="true"]',ref+' remains in the disjoint selection');
  await wait(handle+'[hidden]','disjoint ranges have no active fill handle');
  await select('D4');
  await wait(handle+':not([hidden])','a valid single range restores the handle');
  const beforeRead = await status();
  const readerButton = 'button.document-mode[aria-label="只读"]';
  await down(await mousePoint(cell('E5')));
  const destination = await mousePoint(cell('F7'));
  await move(destination);
  await selected('E5:F7');
  await hit('switch to read mode while the native pointer is captured',readerButton);
  await wait('.worksheet-formula:not(.worksheet-formula-editing)','read mode is active');
  await up(destination);
  await until(()=>evaluate(ui('.worksheet-formula:not(.worksheet-formula-editing) > input:first-child')+'?.value === "D4"'),
    'mode switch cancels the captured selection and restores the previous address');
  await wait(handle+'[hidden]','read mode does not expose a fill target');
  const read = await status();
  assert.deepEqual([read.cursor,read.dirty],[beforeRead.cursor,beforeRead.dirty]);

  await hit('return to the editable worksheet to check capture teardown','.document-mode[aria-label="编辑"]');
  await wait(field,'the worksheet has mounted a new editable grid');
  await baseline();
  await select('D4');
  const oldDocument = await activeDocument();
  const bytes = readFileSync(join(project,filename));
  await evaluate(`window.xlsxClosingGrid = ${ui(grid)};
    document.addEventListener('pointerdown',event=>{window.xlsxClosingPointer=event.pointerId},{capture:true,once:true})`);
  const nearBottom = await edge('E5');
  await down(await mousePoint(cell('E5')));
  try {
    await move(nearBottom);
    await until(()=>evaluate('window.xlsxClosingGrid.hasPointerCapture(window.xlsxClosingPointer)'),
      'an active selection drag still holds the native pointer before closing');
    await until(async()=>await scroll()>45,'the captured pointer has an active edge-scroll frame');
    const title = '.tab button.title[aria-label='+JSON.stringify(filename)+']';
    await hit('close the clean document while the worksheet still holds pointer capture',title+' ~ .tab-close');
    await until(()=>evaluate('!'+ui(title)+' && !window.xlsxClosingGrid.isConnected'),'the captured worksheet is unmounted when the document closes');
    await until(()=>evaluate('!window.xlsxClosingGrid.hasPointerCapture(window.xlsxClosingPointer)'),
      'closing releases pointer capture before mouse-up');
  } finally { await up(nearBottom) }
  assert.deepEqual(readFileSync(join(project,filename)),bytes);
  await host.runtime.dispatch('document.discard',{id:oldDocument}).catch(()=>{});
  if (await evaluate('Boolean('+ui('[data-window=editor] .dock-nav-menu')+') && document.querySelectorAll(".dock").length===1')) {
    await toggleMax(false);
  }
  await openOffice(filename,grid);
  assert.notEqual(await activeDocument(),oldDocument);
  await until(()=>evaluate(ui('.worksheet-formula > input:first-child')+'?.value === "D4"'),
    'reopening restores the prior activity rather than the abandoned selection');
  assert.equal((await status()).dirty,false);
  await shot('xlsx-visual-ui-007-closed-capture-reopened');
  console.log('XLSX-054 XLSX-UI-007 XLSX-UI-011: pointer capture, frozen panes, edge scrolling, cancellation, and fill target availability checked.');
}
