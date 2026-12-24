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
import { strFromU8, unzipSync } from 'fflate';

const file = 'xlsx-27-text-layout-and-auto-fit.xlsx';
export const xlsxVisualMultilineFixtures = [file];
const grid = '.worksheet-grid:not([hidden])';
const bar = '.worksheet-formula-input';
const editor = grid + '.worksheet-editing .worksheet-cell-input';
const resizeHandle = '.worksheet-formula-resize';
const scroller = grid + ' .worksheet-scroll';
const expanded = '.worksheet-formula-toggle[aria-expanded="true"]';
const collapsed = '.worksheet-formula-toggle[aria-expanded="false"]';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const history = label => '.office-quick-actions button:not(:disabled)[aria-label=' + JSON.stringify(label) + ']';
const codes = { Enter:13, Delete:46, Escape:27, End:35, Home:36, ArrowLeft:37, ArrowRight:39, F2:113 };

export async function checkXlsxVisualMultiline({ activeDocument, call, evaluate, hit, host, mouseClick, mousePoint,
  openOffice, pressEnter, project, reopenSavedOffice, resize, savedChecklistSamples, saveDocument, shot, ui, until }) {
  const path = join(project, file);
  const original = unzipSync(readFileSync(path));
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const cells = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view:'grid', sheet:'workbook:sheet:2', rowStart:12, rowCount:2, columnStart:2, columnCount:6,
  })).content.rows.flatMap(row => row.cells);
  const read = async ref => (await cells()).find(item => item.ref === ref);
  const wait = (selector, detail) => until(() => evaluate('Boolean(' + ui(selector) + ')'), detail);
  const value = (selector, expected) => until(() => evaluate(ui(selector) + '?.value === ' + JSON.stringify(expected)), selector + ' has the exact draft');
  const selection = selector => evaluate('[' + ui(selector) + '.selectionStart,' + ui(selector) + '.selectionEnd]');
  const selected = ref => wait(cell(ref) + '.worksheet-active-cell', ref + ' stays active');
  const height = () => evaluate(ui(bar) + '.clientHeight');
  const key = async (key, modifiers = 0) => {
    const params = { key, code:key, modifiers, windowsVirtualKeyCode:codes[key] };
    await call('Input.dispatchKeyEvent', { type:'keyDown', ...params });
    await call('Input.dispatchKeyEvent', { type:'keyUp', ...params });
  };
  const lineBreak = () => key('Enter', 1);
  const type = text => call('Input.insertText', { text });
  const match = async (ref, expected) => {
    try {
      await until(async () => (await read(ref))?.value === expected, ref + ' has the native saved value');
    } catch (error) {
      const diagnostic = await evaluate(`({
        value:${ui(bar)}?.value, mode:${ui(grid)}?.dataset.entryMode, focus:document.activeElement?.className,
        notice:document.querySelector('#notice').textContent,
      })`);
      throw new Error(error.message + ' ' + JSON.stringify({ ...diagnostic, actual:(await read(ref))?.value, revision:(await status()).revision }),
        { cause:error });
    }
  };
  const dragTo = async delta => {
    const start = await mousePoint(resizeHandle);
    const end = { x:start.x, y:start.y + delta };
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...start });
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...start, button:'left', buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...end, button:'left', buttons:1 });
    return () => call('Input.dispatchMouseEvent', { type:'mouseReleased', ...end, button:'left', clickCount:1 });
  };

  await resize(1620, 980);
  await openOffice(file, grid);
  await hit('edit the authored sheet','button.document-mode[aria-label="编辑"]');
  await mouseClick('.worksheet-tab[aria-label="Typography"]');
  await wait(cell('B12'), 'the existing wrapped B12 cell is visible');
  const base = await read('B12');
  const neighbor = await read('G12');
  assert.ok(base.style.wrapText || base.style.whiteSpace === 'pre-wrap', 'the fixture has wrapping enabled on B12');
  const secondLine = await evaluate(`(() => {
    const source = ${ui(cell('B12')+' .worksheet-cell-line:nth-child(2) .worksheet-cell-base')};
    const iterator = document.createTreeWalker(source,NodeFilter.SHOW_TEXT);
    const boundary = document.createRange();
    const text = iterator.nextNode();
    boundary.setStart(text,1);
    boundary.collapse(true);
    const bounds = boundary.getBoundingClientRect();
    return {x:bounds.left+0.05,y:bounds.top+bounds.height/2,position:Number(source.dataset.sourceStart)+1};
  })()`);
  const {position, ...point} = secondLine;
  for (const clickCount of [1,2]) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',buttons:0,clickCount});
  }
  await value(editor,String(base.formulaBarValue ?? base.value).replace(/\r\n?/gu,'\n'));
  assert.deepEqual(await selection(editor),[position,position]);
  assert.equal(await evaluate(`getComputedStyle(${ui(editor)}).cursor`),'text');
  await shot('xlsx-visual-034-second-line-caret');
  await key('Escape');
  await resize(550,910);
  const alignmentAddress = '.worksheet-formula > input:first-child';
  await pressEnter(alignmentAddress,'C12');
  await selected('C12');
  const narrowRevision = (await status()).revision;
  const cluster = '👩‍🔬';
  const accented = 'e\u0301';
  const longDraft = 'go '+cluster+' '+accented+' '+'long entry '.repeat(12);
  await type(longDraft);
  await value(editor,longDraft);
  await key('End');
  assert.deepEqual(await selection(editor),[longDraft.length,longDraft.length]);
  await until(()=>evaluate(ui(editor)+'?.scrollLeft > 0'),'the narrow in-cell editor scrolls with the long text caret');
  assert.ok(await evaluate(`(() => {
    const entry=${ui(editor)}.getBoundingClientRect(),viewport=${ui(scroller)}.getBoundingClientRect();
    return entry.left>=viewport.left && entry.right<=viewport.right+1;
  })()`),'the narrow editor stays inside the visible grid');
  await key('Home');
  assert.deepEqual(await selection(editor),[0,0]);
  for (let step=0;step<3;step++) await key('ArrowRight');
  await key('ArrowRight',8);
  assert.deepEqual(await selection(editor),[3,3+cluster.length]);
  await key('ArrowRight');
  await key('ArrowRight');
  await key('ArrowRight',8);
  assert.deepEqual(await selection(editor),[4+cluster.length,4+cluster.length+accented.length]);
  await key('Home');
  const word = await evaluate(`(() => {
    const input=${ui(editor)}, box=input.getBoundingClientRect(), style=getComputedStyle(input);
    return {x:box.left+9,y:box.top+parseFloat(style.paddingTop)+parseFloat(style.lineHeight)/2};
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...word});
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...word,button:'left',buttons:1,clickCount:1});
  const dragged = {x:word.x+36,y:word.y};
  for (const delta of [10,22,36]) {
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:word.x+delta,y:word.y,button:'left',buttons:1});
  }
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...dragged,button:'left',clickCount:1});
  const draggedRange = await selection(editor);
  assert.ok(draggedRange[1]-draggedRange[0] >= 2,'the native editor pointer drag selects text within the live draft: '+JSON.stringify({draggedRange,word,dragged}));
  await value(editor,longDraft);
  await selected('C12');
  for (const count of [1,2]) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...word,button:'left',buttons:1,clickCount:count});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...word,button:'left',buttons:0,clickCount:count});
  }
  assert.deepEqual(await selection(editor),[0,2],'native double click selects the first word inside the active text editor');
  await shot('xlsx-visual-034-narrow-grapheme-caret');
  await key('Escape');
  assert.equal((await status()).revision,narrowRevision);
  await resize(1620,980);
  await pressEnter(alignmentAddress,'B12');
  await selected('B12');
  await until(()=>evaluate(`document.activeElement === ${ui(grid+' .worksheet-cell-input')}`),'the wrapped cell is ready for native input');
  await type('4507');
  await value(editor, '4507');
  const before = await status();
  await key('ArrowLeft');
  await key('ArrowLeft');
  await lineBreak();
  await value(editor, '45\n07');
  assert.deepEqual(await selection(editor), [3,3]);
  await key('ArrowRight', 8);
  await key('F2');
  await value(bar, '45\n07');
  assert.deepEqual(await selection(bar), [3,4]);
  await selected('B12');

  const barHeight = async () => Number(await evaluate(ui(resizeHandle) + '.getAttribute("aria-valuenow")'));
  const collapsedHeight = await barHeight();
  assert.equal(collapsedHeight, Number(await evaluate(ui(resizeHandle) + '.getAttribute("aria-valuemin")')));
  const draftHeight = await height();
  assert.ok(draftHeight > collapsedHeight, 'the collapsed bar previews both lines of the active draft');
  assert.ok(await evaluate(ui(bar) + '.scrollHeight <= ' + ui(bar) + '.clientHeight + 1'));
  assert.equal(await evaluate(ui(bar) + '.getAttribute("aria-keyshortcuts")'), 'Alt+Enter');
  await mouseClick(collapsed);
  await wait(expanded, 'the formula bar expands without ending text editing');
  const expandedHeight = await height();
  assert.equal(expandedHeight, await barHeight());
  assert.ok(expandedHeight > collapsedHeight * 2);
  assert.ok(expandedHeight > draftHeight, 'expanding gives the draft more room');
  assert.ok(Number(await evaluate(ui(resizeHandle) + '.getAttribute("aria-valuemax")')) >= expandedHeight + 32,
    'the maximized worksheet has room to resize the bar');
  assert.deepEqual(await selection(bar), [3,4]);
  await evaluate(`window.xlsxFormulaResizeEvents = [];
    for (const type of ['pointerdown','pointermove','gotpointercapture','lostpointercapture','pointercancel','pointerup']) {
      document.addEventListener(type,event => {
        const { clientY, pointerId, button, buttons } = event;
        window.xlsxFormulaResizeEvents.push({ type, target:event.target.className, clientY, pointerId, button, buttons });
      },true);
    }`);
  const releaseCancelled = await dragTo(32);
  try {
    await until(async () => await height() >= expandedHeight + 30, 'the pointer drag grows the formula bar');
  } catch (error) {
    throw new Error(error.message + ' ' + JSON.stringify(await evaluate('window.xlsxFormulaResizeEvents')), { cause:error });
  }
  await key('Escape');
  await releaseCancelled();
  assert.equal(await height(), expandedHeight);
  await selected('B12');
  const releaseResized = await dragTo(32);
  await releaseResized();
  await until(async () => await height() >= expandedHeight + 30, 'the released divider keeps the new height');
  const resized = await height();
  assert.deepEqual(await selection(bar), [3,4]);
  await key('Delete');
  await value(bar, '45\n7');
  await key('ArrowRight');
  const extra = Array.from({ length:13 }, (_, index) => 'Note ' + (index + 1));
  for (const line of extra) { await lineBreak(); await type(line) }
  const expected = ['45', '7', ...extra].join('\n');
  await value(bar, expected);
  assert.deepEqual(await selection(bar), [expected.length,expected.length]);
  await until(() => evaluate(ui(bar) + '.scrollTop > 0'), 'the expanded formula bar scrolls to the text caret');
  const pageOffset = await evaluate(ui(scroller) + '.scrollTop');
  const editScroll = await evaluate(ui(bar) + '.scrollTop');
  const at = await mousePoint(bar);
  await call('Input.dispatchMouseEvent', { type:'mouseWheel', ...at, deltaX:0, deltaY:-95 });
  await until(() => evaluate(ui(bar) + '.scrollTop < ' + editScroll), 'physical scrolling works within the formula bar');
  assert.equal(await evaluate(ui(scroller) + '.scrollTop'), pageOffset);
  assert.equal((await status()).revision, before.revision);
  await selected('B12');
  await shot('xlsx-visual-038-expanded-formula-draft');
  await key('Enter');
  await match('B12', expected);
  await selected('B13');
  assert.equal((await status()).cursor, before.cursor + 1);
  await hit('undo all multiline input', history('撤销'));
  await until(async () => (await read('B12'))?.value === base.value, 'undo restores the prior B12');
  await hit('redo all multiline input', history('重做'));
  await match('B12', expected);
  const modified = await read('B12');
  assert.deepEqual([modified.style,modified.textKind],[base.style,'text']);
  assert.deepEqual(await read('G12'),neighbor);

  const currentRevision = String((await status()).revision);
  await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(currentRevision)),
    'the current redone workbook grid has painted');
  await pressEnter(alignmentAddress,'C12');
  await selected('C12');
  await type('47');
  await lineBreak();
  await value(editor, '47\n');
  await key('Enter');
  await match('C12', '47\n');
  await hit('undo the separate trailing line break entry', history('撤销'));
  await until(async () => !(await read('C12'))?.value, 'undo clears the separate cell');
  await hit('redo the separate trailing line break entry', history('重做'));
  await match('C12', '47\n');
  assert.equal((await read('C12')).textKind, 'text');
  await wait(expanded, 'an edit preserves the expanded formula bar');
  await mouseClick(expanded);
  await wait(collapsed, 'collapse leaves the worksheet active');
  await mouseClick(collapsed);
  assert.equal(await height(), resized, 'reopening the bar keeps its resized height');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(saved['xl/styles.xml'],original['xl/styles.xml'], 'the native workbook wrap and font definitions are preserved');
  const xml = strFromU8(saved['xl/worksheets/sheet2.xml']);
  assert.ok(xml.includes(expected) && xml.includes('47\n'), 'the native worksheet contains actual LF characters');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'xlsx-visual-038-multiline-reopened.xlsx'));
  await reopenSavedOffice(file, grid);
  await wait(expanded, 'the formula bar setting survives closing and reopening the workbook');
  assert.equal(await height(),resized);
  await match('B12', expected);
  await match('C12', '47\n');
  assert.deepEqual((await read('B12')).style,base.style);
  assert.deepEqual(await read('G12'),neighbor);
  await shot('xlsx-visual-049-expanded-bar-reopened');
  console.log('XLSX-038 XLSX-049: native Alt+Enter, selection handoff, resizing, independent scrolling, undo/redo and saved LF/wrap formats checked.');
}
