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
import { selectNameBoxRange } from './xlsx-name-box-selection.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { useMacInput } from './check-pdf-ime-desktop.mjs';

const frozen = 'xlsx-06-frozen-panes-merged-grid.xlsx';
const formulas = 'xlsx-11-formula-entry.xlsx';
const validation = 'xlsx-30-validation-release-register.xlsx';
const typedCodes = 'xlsx-33-tide-transfer-record-form.xlsx';
export const xlsxVisualInputFixtures = [frozen, formulas, validation, typedCodes];
const grid = '.worksheet-grid:not([hidden])';
const input = grid + ' .worksheet-cell-input';
const editor = grid + '.worksheet-editing .worksheet-cell-input';
const bar = '.worksheet-formula-editing > .worksheet-formula-input';
const nameBox = '.worksheet-formula-editing > input:first-child';
const alert = '.sheet-validation-alert';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const tab = name => '.worksheet-tab[aria-label=' + JSON.stringify(name) + ']';
const action = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']';
const sheetId = index => 'workbook:sheet:' + index;
const codes = { Enter: 13, Tab: 9, Escape: 27, ArrowRight: 39, F2: 113, F4: 115, '=': 187 };
const sheetXml = (parts, index) => Buffer.from(parts['xl/worksheets/sheet' + index + '.xml']).toString()
  .replace(/(<\/?)[A-Za-z_][\w.-]*:/gu, '$1');
const luminance = color => {
  const [red, green, blue] = color.match(/[\d.]+/gu).map(Number).map(channel => {
    const unit = channel / 255;
    return unit <= 0.04045 ? unit / 12.92 : ((unit + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
};
const contrast = (ink, background) => {
  const a = luminance(ink), b = luminance(background);
  return (Math.max(a,b) + 0.05) / (Math.min(a,b) + 0.05);
};
const cellState = cell => ({
  value: String(cell?.value ?? ''), rawValue: cell?.textKind === 'text' ? undefined : String(cell?.rawValue ?? ''), formula: cell?.formula,
  type: cell?.textKind, style: cell?.style, styleId: cell?.styleId,
});

export async function checkXlsxVisualInput(context) {
  const { activeDocument, call, evaluate, hit, mouseClick, mousePoint, openOffice, pressEnter, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, host, toggleMax, desktopPid } = context;
  const open = async filename => {
    await openOffice(filename, grid);
    await hit('enter the workbook editor', 'button.document-mode[aria-label="编辑"]');
    await wait(bar, 'the worksheet editor is available');
  };
  const wait = (selector, caption) => until(() => evaluate('Boolean(' + ui(selector) + ')'), caption);
  const keyed = async (key, modifiers = 0, typed) => {
    const params = { key, code: key, modifiers, windowsVirtualKeyCode: codes[key] ?? key.toUpperCase().charCodeAt(0),
      ...(typed ? { text: typed, unmodifiedText: typed } : {}) };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...params });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...params });
  };
  const type = text => call('Input.insertText', { text });
  const show = (selector, prop, expected) => until(
    () => evaluate(ui(selector) + '?.' + prop + ' === ' + JSON.stringify(expected)), selector + ' ' + prop + ' is ' + expected);
  const selected = ref => wait(cell(ref) + '.worksheet-active-cell', ref + ' is active');
  const display = (ref, value) => until(() => evaluate(ui(cell(ref)) + '?.textContent.trim() === ' + JSON.stringify(value)), ref + ' displays ' + value);
  const select = async ref => {
    await wait(cell(ref), ref + ' is visible in the active grid');
    await mouseClick(cell(ref));
    await selected(ref);
  };
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const view = async (ref, sheet = 1) => {
    const data = await host.runtime.dispatch('document.preview', {
      id: await activeDocument(), sheet: sheetId(sheet), view: 'grid', rowStart: 1, rowCount: 12, columnStart: 1, columnCount: 10,
    });
    return data.content.rows.flatMap(row => row.cells).find(item => item.ref === ref);
  };
  const persist = async (filename, evidenceName) => {
    await saveDocument();
    const bytes = readFileSync(join(project, filename));
    if (savedChecklistSamples) copyFileSync(join(project, filename), join(savedChecklistSamples, evidenceName));
    await reopenSavedOffice(filename, grid);
    return unzipSync(bytes);
  };
  const selection = control => evaluate('[' + ui(control) + '.selectionStart,' + ui(control) + '.selectionEnd]');
  const compose = text => call('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
  const down = point => call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
  const move = point => call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point, buttons: 1 });
  const up = point => call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
  const undo = () => hit('undo the cell write', action('撤销') + ':not(:disabled)');
  const redo = () => hit('redo the cell write', action('重做') + ':not(:disabled)');
  const modifier = process.platform === 'darwin' ? 4 : 2;
  const activeSheet = name => until(() => evaluate(ui(tab(name)) + '?.getAttribute("aria-selected") === "true"'), name + ' is active');
  const mode = (state,caption) => until(()=>evaluate(ui(grid)+'?.dataset.entryMode === '+JSON.stringify(state)
    +' && '+ui('.worksheet-entry-status')+'?.textContent === '+JSON.stringify(caption)),caption+' is shown in the worksheet status bar');
  await resize(1600, 1000);

  await open(frozen);
  const numericOriginal = await view('D4');
  const textOriginal = await view('E4');
  const adjacent = await view('D5');
  const initial = await status();
  await wait(cell('B2'), 'both frozen divider axes are painted');
  const crossFrom = await mousePoint(cell('B2'));
  const crossTo = await mousePoint(cell('A5'));
  await down(crossFrom);
  await move(crossTo);
  await up(crossTo);
  await show(nameBox, 'value', 'A2:B5');
  await selected('B2');
  assert.equal(await evaluate(ui(cell('A5')) + '.getAttribute("aria-selected")'), 'true');
  await shot('xlsx-visual-017-frozen-quadrant-selection');

  await select('D5');
  const scroller = grid + ' .worksheet-scroll';
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const fixedTop = () => evaluate(ui(cell('B2')) + '.getBoundingClientRect().top - ' + ui(scroller) + '.getBoundingClientRect().top');
  const initialTop = await fixedTop();
  const edgeFrom = await mousePoint(cell('D5'));
  const edgeTo = { x: edgeFrom.x, y: await evaluate(ui(scroller) + '.getBoundingClientRect().bottom - 12') };
  await evaluate(`window.xlsxEdgeEvents=[]; for(const name of ['pointerdown','pointermove','lostpointercapture'])
    document.addEventListener(name,event=>{
      if (window.xlsxEdgeEvents.length<30) window.xlsxEdgeEvents.push([name,event.buttons,event.clientX,event.clientY,event.target.className]);
    },true)`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...edgeFrom,button:'none',buttons:0});
  await down(edgeFrom);
  await move(edgeTo);
  try { await until(() => evaluate(ui(scroller) + '.scrollTop > 45'), 'the range drag scrolls without another pointer event') }
  catch (error) {
    const observations = await evaluate(`({events:window.xlsxEdgeEvents,anchor:${ui(nameBox)}?.value,offset:${ui(scroller)}?.scrollTop})`);
    throw new Error(error.message+' · '+JSON.stringify(observations),{cause:error});
  }
  assert.equal(await fixedTop(), initialTop, 'the fixed row stays stationary during automatic scrolling');
  await selected('D5');
  await keyed('Escape');
  await up(edgeTo);
  await show(nameBox, 'value', 'D5');
  await selected('D5');
  const stopped = await evaluate(ui(scroller) + '.scrollTop');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  assert.equal(await evaluate(ui(scroller) + '.scrollTop'), stopped, 'Escape stops the scroll animation and restores selection');
  assert.equal((await status()).revision, initial.revision);
  await pressEnter(nameBox, 'D4');
  await select('D4');
  const handle = grid + ' .worksheet-fill-handle:not([hidden])';
  await wait(handle, 'the active single cell has one visible fill handle');
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(handle) + ').length'), 1);
  assert.equal(await evaluate(ui(handle) + '.getBoundingClientRect().width'), 14);
  console.log('XLSX-UI-007 XLSX-UI-011 XLSX-008 XLSX-017 XLSX-054: frozen-crossing anchor, edge scroll and Esc, fill hot zone checked.');

  await select('D4');
  assert.equal(await evaluate('document.activeElement.matches(' + JSON.stringify(input) + ')'), true);
  await mode('ready','就绪');
  await keyed('Enter');
  await selected('D5');
  await keyed('Enter', 8);
  await selected('D4');
  assert.equal((await status()).revision, initial.revision);
  await selectNameBoxRange(context, nameBox, 'D4:E5');
  await selected('D4');
  for (const ref of ['D4', 'D5', 'E4', 'E5']) {
    assert.ok(await evaluate('Boolean('+ui(cell(ref)+'[aria-selected=true]')+')'), ref+' remains in the rectangle');
  }
  await keyed('Enter', 8);
  await selected('E5');
  await keyed('Enter');
  await selected('D4');
  await show(nameBox, 'value', 'D4');
  assert.ok(await evaluate('Boolean('+ui(cell('E5')+'[aria-selected=true]')+')'));
  await keyed('Tab');
  await selected('E4');
  await show(nameBox, 'value', 'E4');
  assert.ok(await evaluate('Boolean('+ui(cell('D5')+'[aria-selected=true]')+')'));
  console.log('XLSX-023 XLSX-026: ready Enter, Shift+Enter and in-range Enter/Tab navigation checked in Readings.');

  await select('D4');
  await keyed('8', 0, '8');
  await show(editor, 'value', '8');
  await mode('input','输入');
  await keyed('3', 0, '3');
  await show(bar, 'value', '83');
  await display('D4', String(numericOriginal.value));
  assert.equal((await status()).revision, initial.revision);
  await keyed('Enter');
  await display('D4', '83');
  await selected('D5');
  const number = await view('D4');
  assert.deepEqual([number.textKind, Number(number.rawValue), number.style], ['number', 83, numericOriginal.style]);
  assert.equal((await status()).cursor, initial.cursor + 1);
  await keyed('z', modifier);
  await display('D4', String(numericOriginal.value));
  await selected('D4');
  await keyed('z', modifier | 8);
  await display('D4', '83');
  await selected('D5');
  await select('D4');
  const clickBefore = await status();
  await type('84');
  await show(editor,'value','84');
  await mouseClick(cell('D5'));
  await display('D4','84');
  await selected('D5');
  assert.equal((await status()).cursor,clickBefore.cursor+1);
  await undo();
  await display('D4','83');

  const beforeText = await status();
  const helper = process.env.MOKREW_XLSX_MACOS_IME_HELPER;
  const evidence = () => evaluate('window.xlsxCompositionEvents');
  const writeImeEvidence = async () => {
    if (helper && savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'xlsx-039-macos-pinyin-events.json'),
      JSON.stringify(await evidence(),null,2)+'\n');
  };
  let composition = '中文';
  await select('E4');
  const entryPaint = selector=>evaluate(`(() => {
    const target=${ui(selector)}, paint=getComputedStyle(target);
    return {font:paint.fontFamily,size:paint.fontSize,weight:paint.fontWeight,ink:paint.color,
      fill:paint.backgroundColor,height:target.getBoundingClientRect().height};
  })()`);
  const authoredPaint=await entryPaint(cell('E4'));
  if (helper) {
    await evaluate('window.xlsxCompositionEvents = []; for (const kind of ["compositionstart","compositionupdate","compositionend","keydown","input"]) ' +
      'document.addEventListener(kind, event => { if(event.target.matches(".worksheet-cell-input, .worksheet-formula-input")) ' +
      'window.xlsxCompositionEvents.push({kind, control:event.target.className, data:event.data, key:event.key, composing:event.isComposing, value:event.target.value, trusted:event.isTrusted}) }, true)');
    try {
      await useMacInput(helper, desktopPid, async send => {
        await send('compose');
        await until(() => evaluate('window.xlsxCompositionEvents.some(event => event.kind === "compositionupdate" && event.trusted && event.data)'),
          'macOS Pinyin starts on the clicked worksheet cell');
        await wait(editor, 'system composition opens the editor at E4');
        const livePaint=await entryPaint(editor);
        assert.deepEqual(livePaint,authoredPaint,'native composition retains the cell font, text color, background and row height');
        await shot('xlsx-visual-039-native-pinyin-in-progress');
        await mouseClick('button.document-mode[aria-label="只读"]');
        await until(()=>evaluate('Boolean('+ui(editor)+' && '+ui('button.document-mode[aria-label="只读"]:not([aria-busy])')+')'),
          'a physical switch to read mode retains the unfinished system composition');
        assert.equal((await evidence()).filter(event=>event.kind==='compositionend').length,0);
        assert.equal((await status()).revision,beforeText.revision);
        await shot('xlsx-visual-ui-037-rejected-mode-switch-during-pinyin');
        await send('cancel');
        await until(() => evaluate('!' + ui(editor)), 'cancelling a real candidate leaves the previous cell value');
        await display('E4', String(textOriginal.value));
        await select('E4');
        await send('compose');
        await until(async () => (await evidence()).filter(event => event.kind === 'compositionstart' && event.trusted).length === 2,
          'macOS Pinyin starts the next composition on the same cell');
        await send('confirm');
        await until(async () => {
          const result = (await evidence()).findLast(event => event.kind === 'input' && event.trusted && /\p{Script=Han}/u.test(event.data))?.data;
          if (!result) return false;
          composition = result;
          return true;
        }, 'macOS sends the selected Chinese candidate to the in-cell input');
        if (!(await evidence()).some(event => event.kind === 'compositionend' && event.data === composition)) await send('finish');
        await until(async () => (await evidence()).some(event => event.kind === 'compositionend' && event.data === composition),
          'accepting a Chinese candidate finishes the system composition');
        await show(editor, 'value', composition);
        await selected('E4');
        assert.equal((await status()).revision, beforeText.revision, 'native candidate confirmation has no worksheet mutation');
      });
    } finally {
      await writeImeEvidence();
    }
  } else {
    await compose('待取消');
    await show(editor, 'value', '待取消');
    await compose('');
    await until(() => evaluate('!' + ui(editor)), 'cancelling a ready-state composition leaves the value unchanged');
    await display('E4', String(textOriginal.value));
    await compose('zhongwen');
    await show(editor, 'value', 'zhongwen');
    await keyed('Enter');
    await selected('E4');
    assert.equal((await status()).revision, beforeText.revision, 'candidate confirmation must not write the workbook');
    await compose(composition);
    await type(composition);
    await show(editor, 'value', composition);
  }
  const typed = composition + '校验';
  await type('校验');
  await show(editor, 'value', typed);
  await keyed('Enter');
  await display('E4', typed);
  await selected('E5');
  assert.equal((await status()).cursor, beforeText.cursor + 1);

  await select('E4');
  await keyed('F2');
  await show(editor, 'value', typed);
  await mode('edit','编辑');
  assert.deepEqual(await selection(editor), [typed.length, typed.length], 'F2 places the insertion point at the end of the existing value');
  let extended = typed + '完成';
  if (helper) {
    const beforeAdditional = await status();
    try {
      await useMacInput(helper, desktopPid, async send => {
        async function append(control,tag,prefix) {
          const start = (await evidence()).length;
          const recent = async () => (await evidence()).slice(start).filter(event=>event.control.includes(tag));
          await send('compose');
          await until(async()=> (await recent()).some(event=>event.kind==='compositionupdate' && event.trusted && event.data),
            'real Pinyin composes in '+tag);
          await send('confirm');
          const candidate = await until(async()=> (await recent()).find(event=>event.kind==='input' && event.trusted && /\p{Script=Han}/u.test(event.data))?.data,
            'the system supplies the selected candidate in '+tag);
          const committed = async () => (await recent()).some(event=>event.kind==='compositionend' && event.data===candidate);
          if (!await committed()) await send('finish');
          await until(committed,'the candidate is confirmed in '+tag);
          const value = prefix + candidate;
          await show(control,'value',value);
          assert.equal((await status()).revision,beforeAdditional.revision);
          return value;
        }
        const withCell = await append(editor,'worksheet-cell-input',typed);
        await mouseClick(bar);
        await show(bar,'value',withCell);
        assert.deepEqual(await selection(bar),[withCell.length,withCell.length]);
        extended = await append(bar,'worksheet-formula-input',withCell);
      });
    } finally { await writeImeEvidence() }
  } else {
    await type('完');
    await mouseClick(bar);
    await show(bar, 'value', typed + '完');
    assert.deepEqual(await selection(bar), [typed.length + 1, typed.length + 1]);
    await type('成');
  }
  await keyed('F2');
  await show(editor, 'value', extended);
  assert.deepEqual(await selection(editor), [extended.length, extended.length]);
  await shot('xlsx-visual-035-shared-cell-draft');
  const confirm = '.worksheet-formula-actions button[aria-label="确认输入"]';
  const cancel = '.worksheet-formula-actions button[aria-label="取消输入"]';
  const beforeConfirm = await status();
  const confirmPoint = await mousePoint(confirm);
  await down(confirmPoint);
  assert.equal(await evaluate(ui(confirm)+'.matches(":active")'),true);
  assert.equal((await status()).revision,beforeConfirm.revision);
  await up(confirmPoint);
  await display('E4', extended);
  await selected('E4');
  await mode('ready','就绪');
  assert.equal((await status()).cursor,beforeConfirm.cursor+1);
  assert.ok(await evaluate(`${ui(confirm)}.disabled && ${ui(cancel)}.disabled`));
  await undo();
  await display('E4', typed);
  await redo();
  await display('E4', extended);
  const edited = await view('E4');
  assert.deepEqual([edited.textKind, edited.style], ['text', textOriginal.style]);
  assert.deepEqual(await view('D5'), adjacent);
  const beforeCancel = await status();
  await select('E4');
  await keyed('F2');
  await keyed('F4');
  await show(editor,'value',extended);
  await type('待取消');
  await show(bar, 'value', extended + '待取消');
  const cancelPoint = await mousePoint(cancel);
  await down(cancelPoint);
  assert.equal(await evaluate(ui(cancel)+'.matches(":active")'),true);
  await up(cancelPoint);
  await selected('E4');
  await display('E4', extended);
  assert.equal((await status()).revision, beforeCancel.revision);
  if (helper) {
    await select('E4');
    await keyed('F2');
    await show(editor,'value',extended);
    const start = (await evidence()).length;
    try {
      await useMacInput(helper,desktopPid,async send => {
        await send('compose');
        await until(async()=> (await evidence()).slice(start).some(event=>event.kind==='compositionupdate' && event.trusted),
          'the candidate is active before attempting to switch into the frozen corner');
        await mouseClick(cell('B2'));
        await selected('E4');
        assert.equal((await status()).revision,beforeCancel.revision);
        await mouseClick(nameBox);
        await until(()=>evaluate('document.activeElement === '+ui(nameBox)),'the cell editor can lose focus to the address field');
        await until(async()=> (await evidence()).slice(start).some(event=>event.kind==='compositionend'),
          'leaving the cell control resolves the active system candidate');
        await selected('E4');
        assert.equal((await status()).revision,beforeCancel.revision);
        await mouseClick(bar);
        await until(()=>evaluate('document.activeElement === '+ui(bar)+' && '+ui(bar)+'?.value.startsWith('+JSON.stringify(extended)+')'),
          'formula bar resumes the same worksheet draft after focus loss');
        await keyed('Escape');
        await display('E4',extended);
        await selected('E4');
        assert.equal((await status()).revision,beforeCancel.revision);
      });
    } finally { await writeImeEvidence() }
  }
  let blankInput;
  if (helper) {
    await select('H4');
    const candidateDraft='=IF(1,ROU';
    await type(candidateDraft);
    const completion = '.worksheet-function-candidates';
    await wait(completion,'the in-cell formula candidate is available before composition');
    await mouseClick(bar);
    await show(bar,'value',candidateDraft);
    const argument='.worksheet-formula-arguments[data-function-name="IF"]:not([hidden])';
    await wait(argument+' [data-active-argument]','the formula bar highlights the surrounding IF argument');
    assert.equal(await evaluate(ui(argument+' [data-active-argument]')+'?.textContent'),'value_if_true');
    await wait(completion,'ROUND candidates coexist with the enclosing IF hint');
    await until(()=>evaluate(`(() => {
      const list=${ui(completion)}.getBoundingClientRect();
      const hint=${ui(argument)}.getBoundingClientRect();
      return list.bottom<=hint.top || list.top>=hint.bottom || list.right<=hint.left || list.left>=hint.right;
    })()`),'the parameter hint and candidate list occupy different positions');
    await shot('xlsx-visual-047-nested-hint-and-candidates');
    const prefixStart = (await evidence()).length;
    try {
      await useMacInput(helper,desktopPid,async send => {
        await send('compose');
        await until(async()=> (await evidence()).slice(prefixStart).some(event=>event.kind==='compositionupdate' && event.trusted),
          'the system starts composing in the formula draft');
        assert.equal(await evaluate('Boolean('+ui(completion)+')'),false);
        assert.equal(await evaluate('Boolean('+ui(argument)+')'),false);
        await send('cancel');
        await until(async()=> {
          const events = (await evidence()).slice(prefixStart);
          return events.some(event=>event.kind==='compositionend' && event.data==='')
            && events.some(event=>event.kind==='input' && event.trusted && event.composing && event.value===candidateDraft);
        },
          'the actual system input method cancels its candidate');
        await show(bar,'value',candidateDraft);
        await wait(argument+' [data-active-argument]','the prior parameter hint returns after native composition cancels');
        await selected('H4');
        assert.equal((await status()).revision,beforeCancel.revision);
      });
    } finally { await writeImeEvidence() }
    await mouseClick('.worksheet-formula-actions button[aria-label="取消输入"]');
    await display('H4','');
    console.log('XLSX-046 XLSX-047: the nested parameter hint and function candidates use separate positions and yield to actual macOS Pinyin.');
    const start = (await evidence()).length;
    await select('H4');
    await display('H4','');
    try {
      await useMacInput(helper,desktopPid,async send => {
        await send('compose');
        await wait(editor,'the real input method opens an originally empty cell');
        await send('confirm');
        blankInput = await until(async()=> (await evidence()).slice(start)
          .find(event=>event.kind==='input' && event.trusted && /\p{Script=Han}/u.test(event.data))?.data,
          'the selected Chinese candidate reaches the empty cell');
        if (!(await evidence()).slice(start).some(event=>event.kind==='compositionend' && event.data===blankInput)) await send('finish');
        await until(async()=> (await evidence()).slice(start).some(event=>event.kind==='compositionend' && event.data===blankInput),
          'the composition finishes without navigating away from H4');
        await show(editor,'value',blankInput);
        await selected('H4');
        assert.equal((await status()).revision,beforeCancel.revision);
      });
    } finally { await writeImeEvidence() }
    await keyed('Enter');
    await display('H4',blankInput);
    await selected('H5');
    await undo();
    await display('H4','');
    await redo();
    await display('H4',blankInput);
  }
  const frozenParts = await persist(frozen, 'xlsx-visual-input-readings-reopened.xlsx');
  assert.ok(/<c\b(?=[^>]*\br="D4")(?=[^>]*\bs="2")[^>]*><v>83<\/v><\/c>/u.test(sheetXml(frozenParts, 1)),
    'D4 stores a native number with the original style index');
  assert.ok(sheetXml(frozenParts, 1).includes('<c r="E4" s="2" t="inlineStr"><is><t>' + extended + '</t></is></c>'),
    'E4 stores the composed text with the original style index');
  await display('D4', '83');
  await display('E4', extended);
  assert.deepEqual(cellState(await view('D4')), cellState(number));
  assert.deepEqual(cellState(await view('E4')), cellState(edited));
  assert.deepEqual(cellState(await view('D5')), cellState(adjacent));
  if (blankInput) assert.deepEqual([(await view('H4')).textKind,(await view('H4')).value],['text',blankInput]);
  await shot('xlsx-visual-input-readings-reopened');
  console.log('XLSX-032 XLSX-035 XLSX-037 XLSX-039 XLSX-107: direct entry, ' + (helper ? 'macOS Pinyin and live cell styling' : 'Chromium composition')
    + ', F2/hand-off and styled disk round-trip checked.');
  await toggleMax(false);

  await open(formulas);
  await activeSheet('Dispatch');
  const oldFormula = await view('D4');
  const otherFormula = await view('D5');
  const sourceValues = await Promise.all(['B3','B4','B5'].map(ref => view(ref, 2)));
  const dragRevision=await status();
  await wait(cell('D4'),'the ordinary grid drag has a visible starting cell');
  await wait(cell('D5'),'the next row is visible for the captured drag');
  await wait(tab("Shift's notes"),'the other worksheet tab is available to the pointer');
  const ordinaryStart=await mousePoint(cell('D4'));
  const ordinaryEnd=await mousePoint(cell('D5'));
  const outside=await mousePoint(tab("Shift's notes"));
  await down(ordinaryStart);
  await move(ordinaryEnd);
  await show(nameBox,'value','D4:D5');
  await move(outside);
  await evaluate('new Promise(resolve=>setTimeout(resolve,320))');
  assert.equal(await evaluate(ui(tab('Dispatch'))+'?.getAttribute("aria-selected")'),'true');
  await keyed('Escape');
  await up(outside);
  assert.equal(await evaluate(ui(tab('Dispatch'))+'?.getAttribute("aria-selected")'),'true');
  assert.equal((await status()).revision,dragRevision.revision);
  console.log('XLSX-069: a captured grid drag over another worksheet tab keeps its source sheet and revision.');
  await select('D5');
  await keyed('F2');
  await show(editor, 'value', '=B4');
  await wait(cell('B4') + '[data-sheet-reference-color]', 'the inline source formula paints its reference');
  await keyed('Escape');
  const beforePoint = await status();
  await select('D4');
  await keyed('=', 0, '=');
  await type('B4+SUM(');
  await mouseClick(tab("Shift's notes"));
  await activeSheet("Shift's notes");
  await display('B4', '21');
  assert.equal(await evaluate('Boolean(' + ui(cell('B4') + '[data-sheet-reference-color]') + ')'), false,
    'an unqualified reference belongs only on the originating sheet');
  await mouseClick(cell('B3'));
  await show(bar, 'value', "=B4+SUM('Shift''s notes'!B3");
  await mode('point','取址');
  await keyed('Escape');
  await until(() => evaluate('!' + ui(grid + ' [data-formula-point]')), 'Escape exits point mode while keeping the draft');
  await show(bar, 'value', "=B4+SUM('Shift''s notes'!B3");
  await keyed('Escape');
  await activeSheet('Dispatch');
  await selected('D4');
  assert.equal((await status()).revision, beforePoint.revision);

  await select('D4');
  await keyed('=', 0, '=');
  await show(editor, 'value', '=');
  await type('SUM(');
  await show(bar, 'value', '=SUM(');
  await mouseClick(tab("Shift's notes"));
  await activeSheet("Shift's notes");
  await until(()=>evaluate(ui(nameBox)+'.getAttribute("aria-description")==='+JSON.stringify("'Dispatch'!D4")), "cross-sheet entry retains the originating address");
  await show(bar, 'value', '=SUM(');
  await display('B3', '13');
  await display('B5', '39');
  assert.equal(await evaluate('Boolean(' + ui(grid + ' [data-sheet-reference-color]') + ')'), false);
  const from = await mousePoint(cell('B3'));
  const to = await mousePoint(cell('B5'));
  await down(from);
  await move(to);
  await up(to);
  await show(bar, 'value', "=SUM('Shift''s notes'!B3:B5");
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("td[data-formula-point]"), node => node.dataset.cell)'), ['B3','B4','B5']);
  for (const reference of ['$B$3:$B$5','B$3:B$5','$B3:$B5','B3:B5','$B$3:$B$5']) {
    await keyed('F4');
    await show(bar, 'value', "=SUM('Shift''s notes'!" + reference);
  }
  const colors = () => evaluate('(() => { const field = ' + ui(bar) + ', styled = ' + ui(cell('A1')) +
    ', reference = ' + ui(cell('B3')) + ', token = document.querySelector(".worksheet-formula-reference-text [data-sheet-reference-color]");' +
    ' return [getComputedStyle(field).backgroundColor,getComputedStyle(token).color,getComputedStyle(reference,"::before").borderTopColor,' +
    'getComputedStyle(styled).backgroundColor,getComputedStyle(styled).color,token.dataset.sheetReferenceColor] })()');
  const captureTheme = async theme => {
    await host.runtime.dispatch('settings.set', { values: { appearance: { theme } } });
    await until(() => evaluate('document.documentElement.dataset.theme === ' + JSON.stringify(theme)), theme + ' theme applied');
    await activeSheet("Shift's notes");
    await until(()=>evaluate(ui(nameBox)+'.getAttribute("aria-description")==='+JSON.stringify("'Dispatch'!D4")), "cross-sheet entry retains the originating address");
    await show(bar, 'value', "=SUM('Shift''s notes'!$B$3:$B$5");
    const values = await colors();
    assert.ok(contrast(values[1], values[0]) >= 4.5, theme + ' formula text contrasts against the formula bar');
    assert.ok(contrast(values[2], 'rgb(255,255,255)') >= 3, theme + ' grid marker contrasts against default cells');
    await shot('xlsx-visual-050-other-sheet-reference-' + theme);
    return values;
  };
  const dark = await captureTheme('dark');
  const light = await captureTheme('light');
  assert.notDeepEqual(dark.slice(0, 3), light.slice(0, 3));
  assert.deepEqual(dark.slice(3), light.slice(3), 'theme keeps authored cell paint and logical reference ID');
  await captureTheme('dark');
  await keyed('ArrowRight');
  await type(')');
  const formula = "SUM('Shift''s notes'!$B$3:$B$5)";
  await show(bar, 'value', '=' + formula);
  await keyed('Enter');
  await activeSheet('Dispatch');
  await selected('D4');
  await display('D4', '73');
  const committed = await view('D4');
  assert.deepEqual([committed.formula, committed.textKind, Number(committed.rawValue), committed.style],
    [formula, 'number', 73, oldFormula.style]);
  await undo();
  await selected('D4');
  assert.equal((await view('D4')).formula, oldFormula.formula);
  await redo();
  await display('D4', '73');
  await selected('D4');
  const formulaParts = await persist(formulas, 'xlsx-visual-cross-sheet-formula-reopened.xlsx');
  assert.ok(sheetXml(formulaParts, 1).includes('<f>' + formula + '</f><v>73</v>'), 'D4 stores the native formula and calculated cache');
  await display('D4', '73');
  assert.deepEqual(cellState(await view('D4')), cellState(committed));
  assert.deepEqual(cellState(await view('D5')), cellState(otherFormula));
  assert.deepEqual(await Promise.all(['B3','B4','B5'].map(ref => view(ref, 2))), sourceValues);
  console.log('XLSX-040 XLSX-042 XLSX-045 XLSX-050: inline formula, quoted cross-sheet range, F4, originating cell, recalculation and disk checked.');
  console.log('XLSX-UI-038 XLSX-041: switched dark/light during cross-sheet pointing, checking color contrast, draft, address and authored fill.');
  await toggleMax(false);

  await open(validation);
  const valid = await view('D5');
  const untouched = await view('E5');
  const beforeValidation = await status();
  await select('D5');
  await type('999');
  await show(editor, 'value', '999');
  await mouseClick(cell('D6'));
  await wait(alert + '[data-severity="stop"]', 'cross-cell click reports a blocking validation error');
  await selected('D5');
  assert.equal((await status()).revision, beforeValidation.revision);
  await hit('retry the rejected input in the source cell', alert + ' button[aria-label="重试"]');
  await show(editor, 'value', '999');
  assert.deepEqual(await selection(editor), [0, 3]);
  await type('75');
  await keyed('Enter');
  await display('D5', '75');
  await selected('D6');
  assert.equal((await status()).cursor, beforeValidation.cursor + 1);
  await undo();
  await display('D5', '70');
  await redo();
  await display('D5', '75');
  assert.deepEqual(await view('E5'), untouched);
  const shortLabel = await view('F5');
  const neighbor = await view('D6');
  await select('E5');
  await until(() => evaluate(ui('.sheet-validation-prompt:not([hidden])')+'?.textContent.includes("Torque window")'),
    'the authored torque rule displays its input prompt');
  const beforeWarning = await status();
  await type('999');
  await mouseClick('.worksheet-formula-actions button[aria-label="确认输入"]');
  await wait(alert + '[data-severity="warning"]','an out-of-range torque reports a warning');
  await hit('cancel the torque change',alert + ' button[aria-label="取消"]');
  await display('E5',String(untouched.value));
  assert.equal((await status()).revision,beforeWarning.revision);
  await select('E5');
  await type('999');
  await mouseClick('.worksheet-formula-actions button[aria-label="确认输入"]');
  await wait(alert + '[data-severity="warning"]','the warning offers explicit approval');
  await hit('accept the authored torque warning',alert + ' button[aria-label="仍然输入"]');
  await display('E5','999');
  await selected('E5');
  await undo();
  await display('E5',String(untouched.value));
  await redo();
  await display('E5','999');

  const longLabel = 'Long shipping mark';
  await select('F5');
  await type(longLabel);
  await keyed('Enter');
  const notice='.sheet-validation-information[data-cell="F5"]';
  await wait(notice,'the authored long-label rule is informational');
  await selected('F5');
  await display('F5',longLabel);
  await hit('dismiss the notice after the longer label is already committed',notice+' button[aria-label="关闭提示"]');
  await display('F5',longLabel);
  await selected('F5');
  await undo();
  await display('F5',String(shortLabel.value));
  await redo();
  await display('F5',longLabel);
  const beforeBulk = await status();
  const bulk = ['999','1000','Another long shipping mark'].join('\t');
  const beforeValues = await Promise.all(['D5','E5','F5','D6'].map(ref=>view(ref)));
  await select('D5');
  await evaluate('navigator.clipboard.writeText(' + JSON.stringify(bulk) + ')');
  await keyed('v',modifier);
  await wait(alert + '[data-severity="stop"]','a blocked cell rejects the entire pasted row');
  assert.ok(await evaluate(ui(alert)+'?.textContent.includes("D5")'));
  await hit('cancel the invalid row as a single unit',alert + ' button[aria-label="取消"]');
  await selected('D5');
  assert.equal((await status()).revision,beforeBulk.revision);
  assert.deepEqual(await Promise.all(['D5','E5','F5','D6'].map(ref=>view(ref))),beforeValues);
  assert.equal(await evaluate('navigator.clipboard.readText()'),bulk);
  await hit('open the Home ribbon for native clipboard checks','[role=tab][aria-label="开始"]');
  const ribbon = title => '.document-ribbon button[aria-label='+JSON.stringify(title)+']:not(:disabled)';
  const clipboard = grid+' .worksheet-copy-outline';
  const nativeClipboard = async (range, operation) => {
    await selectNameBoxRange(context, nameBox, range);
    await wait(ribbon(operation),'native '+operation+' is enabled');
    await mouseClick(ribbon(operation));
    await wait(clipboard,'the native source is marked');
    await select('C5');
  };
  const beforeNative = await status();
  const nativeReferences = ['C5','D5','E5','C6','D6'];
  const nativeOriginal = await Promise.all(nativeReferences.map(ref => view(ref)));
  for (const [operation,paste] of [['复制选区','values'],['复制选区','all'],['剪切选区','all']]) {
    await nativeClipboard('C6:D6',operation);
    if (paste === 'values') {
      await hit('open special paste',ribbon('选择性粘贴'));
      await hit('paste native worksheet values','[role=menuitem][aria-label="仅数值"]');
    }
    else await keyed('v',modifier);
    await wait(alert+'[data-severity="stop"]','D5 blocks a native clipboard write to C5:D5');
    assert.match(await evaluate(ui(alert)+'?.textContent'),/Pressure outside limits.*D5/su);
    await hit('leave the source and destination values unchanged',alert+' button[aria-label="取消"]');
    await selected('C5');
    await wait(clipboard,'failed native clipboard write keeps the source marked');
    assert.equal((await status()).revision,beforeNative.revision);
    assert.deepEqual(await Promise.all(nativeReferences.map(ref => view(ref))),nativeOriginal);
    assert.equal(await evaluate('navigator.clipboard.readText()'),'Visual, assisted\t90');
    assert.ok(await evaluate(ui(grid)+'.contains(document.activeElement)'), 'blocked paste returns focus to the grid');
    await keyed('Escape');
    await until(()=>evaluate('!'+ui(clipboard)),'Escape clears the tracked source after a blocked paste');
  }
  await nativeClipboard('C7:D7','复制选区');
  await hit('open special paste',ribbon('选择性粘贴'));
  await hit('paste the accepted native values as one revision','[role=menuitem][aria-label="仅数值"]');
  await display('C5','液压');
  await display('D5','63');
  await show(nameBox,'value','C5');
  assert.equal(await evaluate(ui(nameBox)+'.getAttribute("aria-description")'),'C5:D5');
  assert.equal((await status()).cursor,beforeNative.cursor+1);
  assert.deepEqual((await view('D5')).style,valid.style);
  await undo();
  await display('D5','75');
  await display('C5','Hydrostatic');
  await redo();
  await display('D5','63');
  await display('C5','液压');
  await shot('xlsx-visual-112-native-validation-retry');
  const fill = grid+' .worksheet-fill-handle:not([hidden])';
  const dragFill = async (source, destination) => {
    await selectNameBoxRange(context, nameBox, source);
    const begin = await mousePoint(fill);
    const finish = await mousePoint(cell(destination));
    await down(begin);
    await move(finish);
    await wait(cell(destination)+'[data-fill-preview]','the fill gesture previews '+destination);
    await up(finish);
  };
  const beforeFill = await status();
  const fillOriginal = await Promise.all(['C6','D6','C7','D7'].map(ref=>view(ref)));
  await dragFill('C6:D6','D7');
  await wait(alert+'[data-severity="stop"]','the native fill rejects the invalid pressure in row 7');
  await hit('cancel the blocked fill without clearing the source',alert+' button[aria-label="取消"]');
  assert.equal((await status()).revision,beforeFill.revision);
  assert.deepEqual(await Promise.all(['C6','D6','C7','D7'].map(ref=>view(ref))),fillOriginal);
  const seedLimit = await view('G6');
  await dragFill('G5','G6');
  await display('G6','61');
  assert.equal((await status()).cursor,beforeFill.cursor+1);
  await undo();
  await display('G6',String(seedLimit.value));
  await redo();
  await display('G6','61');
  assert.deepEqual((await view('G6')).style,(await view('G5')).style);
  await shot('xlsx-visual-112-accepted-fill-after-rejection');
  await persist(validation, 'xlsx-visual-validation-reopened.xlsx');
  await display('D5', '63');
  await display('C5','液压');
  await display('G6','61');
  const corrected = await view('D5');
  assert.deepEqual([corrected.textKind, Number(corrected.rawValue), corrected.style], ['number', 63, valid.style]);
  assert.deepEqual([(await view('E5')).value,(await view('E5')).style],['999',untouched.style]);
  assert.deepEqual([(await view('F5')).value,(await view('F5')).style],[longLabel,shortLabel.style]);
  assert.deepEqual(await view('D6'),neighbor);
  console.log('XLSX-037 XLSX-090 XLSX-112: blocking, warning, information and atomic paste rejection with undo/redo and disk checked.');
  await toggleMax(false);

  await open(typedCodes);
  const formatted = await view('B5');
  const nextCode = cellState(await view('B6'));
  assert.equal(formatted.style.numberFormat, '@');
  await select('B5');
  await type('=A1');
  await show(editor, 'value', '=A1');
  await keyed('Enter');
  await display('B5', '=A1');
  assert.equal((await view('B5')).formula, undefined);
  await select('B5');
  await type('00087');
  await keyed('Enter');
  await display('B5', '00087');
  await undo();
  await display('B5', '=A1');
  await redo();
  await display('B5', '00087');
  await persist(typedCodes, 'xlsx-visual-text-format-reopened.xlsx');
  await display('B5', '00087');
  const code = await view('B5');
  assert.deepEqual([code.textKind, code.styleId, code.style], ['text', formatted.styleId, formatted.style]);
  assert.deepEqual(cellState(await view('B6')), nextCode);
  console.log('XLSX-032 XLSX-037: text-formatted B5 retains leading zeroes and accepts a literal =A1, with unchanged neighbor B6.');
}
