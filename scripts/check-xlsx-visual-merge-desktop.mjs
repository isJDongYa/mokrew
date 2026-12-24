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

const layout = 'xlsx-25-merge-anchors-and-edit-policy.xlsx';
const metadata = 'xlsx-26-metadata-merge-and-split.xlsx';
const table = 'xlsx-04-tables-validation-review.xlsx';
const protectedBook = 'xlsx-39-transitional-calibration-schema.xlsx';
const spill = 'xlsx-130-already-blocked-dynamic-array.xlsx';
export const xlsxVisualMergeFixtures = [layout, metadata, table, protectedBook, spill];

export async function checkXlsxVisualMerge(context, checkRestrictions = true) {
  const { activeDocument, call, evaluate, gridValue, hit, host, mousePoint, openOffice, passed, pressEnter, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until, mouseClick, valueOf } = context;
  const edit = async () => {
    if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) {
      await hit('enable worksheet editing','button.document-mode[aria-label="编辑"]');
    }
    await until(() => evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'editable worksheet controls loaded');
  };
  const key = async (key, code) => {
    await call('Input.dispatchKeyEvent',{type:'keyDown', key, code:key, windowsVirtualKeyCode:code});
    await call('Input.dispatchKeyEvent',{type:'keyUp', key, code:key, windowsVirtualKeyCode:code});
  };
  const verifyRange = async (field, range, visibleEnd = range.split(':')[1]) => {
    const [first] = range.split(':');
    const active = '.worksheet-active-cell[data-cell="' + first + '"]';
    const selected = 'td[data-cell="' + visibleEnd + '"][aria-selected="true"]';
    await until(() => evaluate(`${ui(field)}?.value === ${JSON.stringify(first)} && Boolean(${ui(active)} && ${ui(selected)})`),
      `${first} is active and ${visibleEnd} belongs to the typed range ${range}`);
  };
  // XLSX-MERGES-BEGIN
  {
    const name = layout;
    const field = '.worksheet-formula > input:first-child';
    const formula = '.worksheet-formula-input';
    const cell = ref => 'td[data-cell="' + ref + '"]';
    const active = ref => '.worksheet-active-cell[data-cell="' + ref + '"]';
    const go = async (range, ref, shown = ref) => {
      await pressEnter(field, range);
      if (range.includes(':')) return verifyRange(field, range);
      await until(() => evaluate(`${ui(field)}?.value === ${JSON.stringify(shown)} && Boolean(${ui(active(ref))})`),
        `the selection ${range} identifies the edit cell ${ref}`).catch(async error=>{
          await shot('merge-unexpected-selection');
          const actual=await evaluate(`[${ui(field)}?.value,document.querySelector('.worksheet-active-cell')?.dataset.cell,document.activeElement.className]`);
          throw new Error(error.message+' '+JSON.stringify(actual));
        });
    };
    const span = (ref, text, rows, columns) => until(() => evaluate(`(() => {
      const td = ${ui(cell(ref))};
      return td?.rowSpan === ${rows} && td?.colSpan === ${columns} && td.textContent === ${JSON.stringify(text)};
    })()`), `the anchor ${ref} paints once across ${rows} rows and ${columns} columns`);
    const scroller = '.worksheet-scroll';
    const ribbon = label => '.office-ribbon-body button[aria-label="' + label + '"]:not(:disabled)';
    const option = label => '[role=menuitem][aria-label="' + label + '"]';
    const inspect = async (id, sheet, request) => (await host.runtime.dispatch('document.preview', { id, sheet, ...request })).content;
    await resize(1536, 960);
    await openOffice(name, '.worksheet-grid');
    await gridValue('Layout', 'B5', 'P1 transfer clearance');
    await until(() => evaluate(`Boolean(${ui('.worksheet-cross-merge ' + cell('B5'))})
      && document.querySelectorAll(${JSON.stringify(cell('B5'))}).length === 1`), 'one anchor covers both freeze boundaries');
    await span('B9', 'Chain B', 3, 1);
    await hit('open the native worksheet print projection', '.document-reading-controls button[aria-label="打印预览"]');
    const paper = '.sheet-paper[data-document-page="1"] td[title="B5"]';
    await until(() => evaluate(`${ui(paper)}?.textContent === 'P1 transfer clearance'
      && ${ui(paper)}.rowSpan === 3 && ${ui(paper)}.colSpan === 3`), 'print retains the native anchor and its two spans');
    await hit('return to the worksheet grid', '.document-reading-controls button[aria-label="工作表网格"]');
    await until(() => evaluate(`Boolean(${ui(cell('G14'))})`), 'worksheet grid finishes repainting after print');
    await evaluate(`${ui(scroller)}.scrollTo(1200, 1000)`);
    await until(() => evaluate(`${ui(scroller)}?.scrollTop >= 950 && ${ui(scroller)}.scrollLeft >= 1150
      && ${ui(cell('G14'))}?.textContent === 'Distant survey corridor'`), 'the anchor value paints even when its real row and column are outside the grid window');
    passed('XLSX-R031');
    await edit();
    await until(() => evaluate(`Boolean(${ui(field)} && ${ui('.worksheet-formula-editing')})`), 'edit formula bar is mounted');
    await go('C6', 'B5', 'B5');
    assert.equal(await evaluate(`${ui(formula)}.value`), 'P1 transfer clearance');
    const points = await evaluate(`(() => {
      const bounds = ${ui(cell('B5'))}.getBoundingClientRect();
      return [{x:bounds.left+1.5,y:bounds.top+1.5},{x:bounds.right-1.5,y:bounds.bottom-1.5}];
    })()`);
    for (const point of points) {
      await go('E5','E5');
      await call('Input.dispatchMouseEvent', {type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent', {type:'mouseReleased',...point,button:'left',buttons:0,clickCount:1});
      await until(() => evaluate(`${ui(field)}?.value === 'B5' && Boolean(${ui(active('B5'))})`),
        'a visible edge of a cross-frozen merged cell selects its source');
    }
    await key('ArrowRight',39);
    await until(() => evaluate(`${ui(field)}?.value === 'E5' && Boolean(${ui(active('E5'))})`), 'the arrow passes the complete merged region');
    await go('D7', 'B5', 'B5');
    await key('F2',113);
    await until(() => evaluate(`${ui('.worksheet-editing .worksheet-cell-input')}?.value === 'P1 transfer clearance'`),
      'F2 opens the actual upper-left editor for a covered address');
    await pressEnter('.worksheet-editing .worksheet-cell-input', 'P1 transfer clearance reviewed');
    await gridValue('Layout', 'B5', 'P1 transfer clearance reviewed');
    assert.equal(await evaluate(`Boolean(${ui(cell('D7'))})`), false);
    passed('XLSX-E048');

    const id = await activeDocument();
    const status = () => host.runtime.dispatch('document.status', { id });
    if (checkRestrictions) {
      const beforePoint = await status();
      await go('E5','E5');
      await call('Input.insertText',{text:'=COUNT('});
      await until(()=>evaluate(`${ui(formula)}?.value === '=COUNT('`),'formula entry awaits a reference');
      const far = await evaluate(`(() => {
        const rect=${ui(cell('B5'))}.getBoundingClientRect();
        return {x:rect.right-2,y:rect.bottom-2};
      })()`);
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...far,button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...far,button:'left',buttons:0,clickCount:1});
      await until(()=>evaluate(`${ui(formula)}?.value === '=COUNT(B5' && ${ui(cell('B5'))}.hasAttribute('data-formula-point')`),
        'the opposite corner uses the merge anchor as the formula reference');
      await shot('xlsx-visual-006-merged-formula-reference');
      await key('Escape',27);
      await key('Escape',27);
      assert.equal((await status()).revision,beforePoint.revision);
      await go('F5','F5');
      await call('Input.insertText',{text:'=COUNT($E$6:$F$7)'});
      await until(()=>evaluate(`${ui(formula)}?.value === '=COUNT($E$6:$F$7)'`),'a second formula holds a two-cell corner reference');
      await mouseClick(formula);
      await evaluate(`(() => {
        const input=${ui(formula)};
        input.setSelectionRange(13,13);
        input.dispatchEvent(new Event('select',{bubbles:true}));
      })()`);
      const corner=cell('F7')+' .worksheet-reference-grip[data-vertical="end"][data-horizontal="end"]';
      const from=await until(()=>mousePoint(corner),'the current formula exposes its reference resize corner');
      const to=await evaluate(`(() => {
        const box=${ui(cell('B5'))}.getBoundingClientRect();
        return {x:box.right-3,y:box.bottom-3};
      })()`);
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
      await until(()=>evaluate(`${ui(formula)}?.value === '=COUNT($E$6:$B$5)'`),'resizing onto a covered cell names its real merge anchor');
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',buttons:0,clickCount:1});
      await shot('xlsx-visual-044-resize-to-merged-anchor');
      await key('Escape',27);
      await until(()=>evaluate('!document.querySelector("td[data-formula-point]")'),'leave reference picking');
      if (await evaluate(ui(formula)+'?.value === "=COUNT($E$6:$B$5)"')) await key('Escape',27);
      await until(()=>evaluate(ui(formula)+'?.value !== "=COUNT($E$6:$B$5)"'),'discard the formula draft');
      assert.equal((await status()).revision,beforePoint.revision);
      console.log('XLSX-044: resizing a reference onto the far side of a merged block uses its real anchor and preserves both absolute flags.');
    }
    await hit('show the home commands for merged selections', '[role=tab][aria-label="开始"]');
    if (checkRestrictions) {
      const isolate=process.env.MOKREW_XLSX_ISOLATE_MERGE_CLIPBOARD==='1';
      if (isolate) await evaluate(`(()=>{
        let items=[];
        Object.defineProperty(navigator,'clipboard',{configurable:true,value:{
          write:async value=>{items=value},
          read:async()=>items,
          readText:async()=>items.length?(await items[0].getType('text/plain')).text():'',
        }});
      })()`);
      await go('E5:F5');
      await mouseClick(ribbon('复制选区'));
      if (isolate) await until(()=>evaluate(`navigator.clipboard.read().then(items=>items.some(item=>
        item.types.includes('web application/x-mokrew-sheet-selection')&&item.types.includes('text/plain')))`),
        'the local clipboard holds both the native marker and text');
      await until(()=>evaluate('Boolean('+ui('.worksheet-copy-outline')+')'),'copy the cells adjacent to the merged target');
      await go('D7','B5','B5');
      const before = await status();
      await hit('open special paste',ribbon('选择性粘贴'));
      await hit('paste two native values into the merged destination','[role=menuitem][aria-label="仅数值"]');
      await until(()=>evaluate(ui('#notice')+'?.textContent.includes("属于合并区域 B5:D7")'),
        'a partial paste explains the merged range and how to retry');
      assert.equal((await status()).revision,before.revision);
      await gridValue('Layout','B5','P1 transfer clearance reviewed');
      const merges = (await inspect(id,undefined,{view:'workbench'})).workbook.sheets[0].merges;
      assert.ok(merges.some(merge=>merge.reference==='B5:D7' && merge.topLeftCell==='B5'));
      await key('Escape',27);
    }
    const unmergeButton = ribbon('取消合并');
    await go('D7','B5','B5');
    await until(() => evaluate(`Boolean(${ui(unmergeButton)} && ${ui(active('B5'))})`), 'the original merged selection is active');
    const beforeUnmerge = await status();
    await evaluate(`(() => {
      const name = ${ui(field)};
      const control = ${ui(unmergeButton)};
      name.focus();
      name.value = 'B7:B10';
      name.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
      if (name.value !== 'B5') throw new Error('The typed range must focus the B5 merge anchor');
      control.click();
    })()`);
    await until(async () => {
      const result = await inspect(id, undefined, { view: 'workbench' });
      const ranges = result.workbook.sheets[0].merges.map(item => item.reference);
      return !ranges.includes('B5:D7') && !ranges.includes('B9:B11') && ranges.includes('F7:H7');
    }, 'the immediate unmerge command uses both ranges in the current selection');
    await span('B5', 'P1 transfer clearance reviewed', 1, 1);
    await go('B9', 'B9');
    await span('B9', 'Chain B', 1, 1);
    await go('F7', 'F7');
    await span('F7', 'Gate 12 dock window', 1, 3);
    assert.equal((await status()).cursor, beforeUnmerge.cursor + 1);
    assert.ok(await evaluate(`Boolean(${ui(cell('D7'))} && ${ui(cell('B10'))})`));
    passed('XLSX-E134');

    await gridValue('Editing', 'C5', '11');
    const editing = 'workbook:sheet:2';
    const readArea = async () => Object.fromEntries((await inspect(id,editing,{view:'grid',rowStart:5,rowCount:2,columnStart:1,columnCount:5}))
      .rows.flatMap(row => row.cells.map(cell => [cell.ref,cell])));
    await go('A6','A6');
    const addHidden = await mousePoint('.worksheet-grid:not([hidden]) .worksheet-row-heads [data-index="6"]');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...addHidden,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...addHidden,button:'right',buttons:0,clickCount:1});
    await hit('hide row 6 before merging',option('隐藏行'));
    await until(() => evaluate(`!${ui(cell('A6'))}`),'the sixth row is hidden');
    const original = await readArea();
    await pressEnter(field,'B5:D6');
    await verifyRange(field,'B5:D6','D5');
    const beforeMerge = await status();
    const mergeButton = ribbon('合并单元格');
    const joinContents = option('合并内容');
    const keep = option('保留左上格并清空其他内容');
    await hit('open merge rules for the populated region', mergeButton);
    await until(() => evaluate(`Boolean(${ui(joinContents)} && ${ui(keep)})`), 'both merge rules are shown');
    await key('Escape',27);
    await until(() => evaluate(`!${ui(keep)}`), 'Escape closes the rule menu without a revision');
    assert.equal((await status()).cursor, beforeMerge.cursor);
    assert.equal(await gridValue('Editing', 'C5', '11'), '11');
    await hit('reopen the same merge rules', mergeButton);
    const description = '[role=menu] .menu-label';
    await until(() => evaluate(`${ui(description)}?.textContent.includes('B5:D6 · 保留 B5')
      && ${ui(description)}?.textContent.includes('C5 11')
      && ${ui(description)}?.textContent.includes('D5 =C5+3') && ${ui(description)}?.textContent.includes('含 1 个隐藏行') && ${ui(joinContents)}?.getAttribute('aria-pressed')==='true' && ${ui(keep)}?.getAttribute('aria-pressed')==='false'`),
      'the exact anchor and covered values and formula are disclosed before confirmation');
    await shot('xlsx-visual-113-merge-content-confirmation');
    await hit('cancel the proposed content-removing merge',option('取消'));
    assert.equal((await status()).revision,beforeMerge.revision);
    assert.deepEqual(await readArea(),original);
    await hit('reopen the content-removing merge',mergeButton);
    await hit('select the upper-left retention rule', keep);
    assert.equal((await status()).revision,beforeMerge.revision);
    assert.deepEqual(await readArea(),original);
    await hit('confirm clearing the covered contents',option('确定'));
    await span('B5', '74', 1, 3);
    assert.equal((await status()).cursor,beforeMerge.cursor+1);
    assert.equal(await evaluate(`Boolean(${ui(cell('C5'))} || ${ui(cell('D5'))})`), false);
    await gridValue('Audit', 'B6', '0');
    await gridValue('Audit', 'B7', '0');
    await gridValue('Audit', 'B8', '74');
    await hit('undo the content-removing merge', 'button[aria-label="撤销"]:not(:disabled)');
    await gridValue('Audit', 'B8', '99');
    await gridValue('Editing', 'C5', '11');
    assert.deepEqual(await readArea(),original,'undo restores the independent cells, their formulas, borders, and neighbors');
    await hit('redo the merge with the same rule', 'button[aria-label="重做"]:not(:disabled)');
    await span('B5', '74', 1, 3);
    await go('B8:C8');
    const beforeEmpty = await status();
    await hit('merge an empty covered cell without a destructive confirmation',mergeButton);
    await span('B8', 'Ready for release', 1, 2);
    assert.equal((await status()).cursor,beforeEmpty.cursor+1);
    assert.equal(await evaluate('Boolean('+ui(keep)+')'),false);
    if (checkRestrictions) {
      const rule = '.sheet-validation-dialog';
      const source = rule+' [aria-label="来源"]';
      const mergedCells = async document => (await inspect(document,editing,{view:'grid',rowStart:8,rowCount:1,columnStart:2,columnCount:3})).rows[0].cells;
      const original = await mergedCells(id);
      await go('C8','B8','B8');
      await hit('show the Data ribbon','[role=tab][aria-label="数据"]');
      await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
      await hit('add a list rule to the merged anchor','[data-office-command="有效性"]');
      await valueOf(rule+' select[aria-label="允许"]','list');
      await shot('merge-validation-settings');
      await until(()=>evaluate('Boolean('+ui(source)+')'),'the original editable target is in the validation form');
      assert.equal(await evaluate(ui(rule+' [aria-label="应用范围"]')+'.value'),'B8');
      await valueOf(source,'Ready for release,Approved for release');
      await hit('write the validation rule',rule+' button[type=submit]');
      await until(()=>evaluate('!'+ui(rule)),'validation rule is written and the form closes');
      await go('C8','B8','B8');
      const beforeInvalid = await status();
      const inCell = '.worksheet-editing .worksheet-cell-input';
      await call('Input.insertText',{text:'Declined'});
      await until(()=>evaluate(`${ui(inCell)}?.value === 'Declined'`),'the covered address starts entry in the merge anchor');
      await key('Enter',13);
      await until(()=>evaluate('Boolean('+ui('.sheet-validation-alert[data-severity="stop"]')+')'),
        'the rule attached to the anchor rejects input started from a covered cell');
      assert.equal((await status()).revision,beforeInvalid.revision);
      assert.deepEqual(await mergedCells(id),original);
      await shot('xlsx-visual-006-merged-validation-blocks');
      await hit('correct the value at the same merged cell','.sheet-validation-alert button[aria-label="重试"]');
      await pressEnter(inCell,'Approved for release');
      await span('B8','Approved for release',1,2);
      const saved = await mergedCells(id);
      assert.equal(saved[0].textKind,'text');
      assert.deepEqual(saved[0].style,original[0].style);
      assert.deepEqual(saved.slice(1),original.slice(1));
      await hit('undo the merged value','button[aria-label="撤销"]:not(:disabled)');
      await span('B8','Ready for release',1,2);
      assert.deepEqual(await mergedCells(id),original);
      await hit('redo the merged value','button[aria-label="重做"]:not(:disabled)');
      await span('B8','Approved for release',1,2);
      assert.deepEqual(await mergedCells(id),saved);
    }
    await saveDocument();
    if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'xlsx-25-visual-merged-reopened.xlsx'));
    await reopenSavedOffice(name,'.worksheet-grid:not([hidden])');
    const reopened = await activeDocument();
    const sheets = (await inspect(reopened, undefined, { view: 'workbench' })).workbook.sheets;
    assert.equal(sheets[0].merges.some(merge => merge.reference === 'B5:D7' || merge.reference === 'B9:B11'), false);
    assert.ok(sheets[0].merges.some(merge => merge.reference === 'F7:H7'));
    assert.ok(sheets[1].merges.some(merge => merge.reference === 'B5:D6' && merge.topLeftCell === 'B5'));
    assert.ok(sheets[1].merges.some(merge => merge.reference === 'B8:C8' && merge.topLeftCell === 'B8'));
    if (checkRestrictions) {
      assert.ok(sheets[1].dataValidations.some(rule => rule.ranges.includes('B8') && rule.type==='list'));
      await gridValue('Editing','B8','Approved for release');
      await go('C8','B8','B8');
      console.log('XLSX-006: physical merge hit, formula source, input validation and persisted anchor checked.');
    }
    const audit = await inspect(reopened, sheets[2].id, { view: 'grid', rowStart: 5, rowCount: 5, columnStart: 2, columnCount: 1 });
    assert.deepEqual(audit.rows.map(row => String(row.cells[0].value)), ['74', '0', '0', '74', '11']);
    await gridValue('Editing','B5','74');
    assert.equal(await evaluate(`Boolean(${ui(cell('A6'))})`),false);
    passed('XLSX-E133');
    await shot('checklist-xlsx-merge-rules');
    await toggleMax(false);
    await resize(1280, 900);
  }
  // XLSX-MERGES-END

  // XLSX-METADATA-BEGIN
  {
    const name = metadata;
    const field = '.worksheet-formula > input:first-child';
    const cell = ref => `td[data-cell="${ref}"]`;
    const active = ref => `.worksheet-active-cell[data-cell="${ref}"]`;
    const ribbon = label => `.office-ribbon-body button[aria-label="${label}"]:not(:disabled)`;
    const go = async (range, ref) => {
      await pressEnter(field, range);
      if (range.includes(':')) return verifyRange(field, range);
      await until(() => evaluate(`Boolean(${ui(active(ref))})`), `metadata worksheet selects ${range}`);
    };
    const span = (ref, text, rows, columns) => until(() => evaluate(`(() => {
      const td = ${ui(cell(ref))};
      return td?.rowSpan === ${rows} && td?.colSpan === ${columns} && td.textContent.trim() === ${JSON.stringify(text)};
    })()`), `metadata anchor ${ref} spans ${rows} rows and ${columns} columns`);
    const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
      'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
    const inspect = (session, tab, ref) => [...session.ast().worksheets.values()][tab].cells.find(cell => cell.reference === ref);
    const types = block => block?.records.map(({ type, valueIndex }) => [type.name, valueIndex]);
    await resize(1536, 960);
    await openOffice(name, '.worksheet-grid');
    await gridValue('Treatment', 'B5', 'Anchor clearance');
    await gridValue('Treatment', 'C6', 'Support clamp');
    await gridValue('Shared', 'B8', 'Anchor clearance');
    await gridValue('Treatment', 'B9', 'Split review');
    passed('XLSX-P112', 'XLSX-P113');

    await edit();
    await until(() => evaluate(`Boolean(${ui('.worksheet-formula-editing')})`), 'metadata formula bar is editable');
    await hit('show merged cell commands for metadata', '[role=tab][aria-label="开始"]');
    await go('B5:D6');
    await hit('show the metadata merge policy', ribbon('合并单元格'));
    await hit('keep the rich upper-left cell', '[role=menuitem][aria-label="保留左上格并清空其他内容"]');
    await hit('confirm keeping the rich upper-left cell', '[role=menuitem][aria-label="确定"]');
    await span('B5', 'Anchor clearance', 2, 3);
    await gridValue('Audit', 'B5', '0');
    await gridValue('Audit', 'B6', '0');
    await gridValue('Audit', 'B7', '11');

    await gridValue('Treatment', 'B9', 'Split review');
    await go('B9', 'B9');
    await hit('unmerge the split-metadata fixture range', ribbon('取消合并'));
    await span('B9', 'Split review', 1, 1);
    await gridValue('Treatment', 'C9', '');
    await saveDocument();
    const saved = readFileSync(join(project, name));
    const reopened = createXlsxDocumentSession(name, saved);
    assert.deepEqual(types(inspect(reopened, 0, 'B5').metadata.cell), [['ReviewKeep', 0], ['ReviewReplicate', 0]]);
    assert.equal(inspect(reopened, 0, 'C6').metadata, undefined);
    assert.equal(inspect(reopened, 0, 'C6').styleIndex > 0, true);
    assert.equal(inspect(reopened, 1, 'B5').metadata.richValue.displayText, 'Anchor clearance');
    assert.deepEqual(['B5', 'B6', 'B7', 'B8', 'B9'].map(ref => inspect(reopened, 2, ref).content.value), [0, 0, 11, 11, true]);
    assert.equal(inspect(reopened, 2, 'G5').formula.kind, 'dynamicArray');
    passed('XLSX-E133');

    assert.equal(inspect(reopened, 0, 'B9').metadata.richValue.displayText, 'Split review');
    assert.deepEqual(types(inspect(reopened, 0, 'C9').metadata.cell), [['ReviewNeighbor', 0], ['ReviewReplicate', 0]]);
    assert.deepEqual(types(inspect(reopened, 0, 'C9').metadata.value), [['ValueNeighbor', 0], ['ValueReplicate', 1]]);
    assert.deepEqual(types(inspect(reopened, 0, 'C10').metadata.cell), [['ReviewReplicate', 0]]);
    assert.deepEqual(types(inspect(reopened, 0, 'C10').metadata.value), [['ValueReplicate', 1]]);
    if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'xlsx-26-visual-metadata-reopened.xlsx'));
    await reopenSavedOffice(name,'.worksheet-grid:not([hidden])');
    await gridValue('Treatment','B5','Anchor clearance');
    passed('XLSX-E134');
    await shot('checklist-xlsx-merge-metadata');
    await toggleMax(false);
    await resize(1280, 900);
  }
  // XLSX-METADATA-END
  if (checkRestrictions) {
    for (const [file, range, reason] of [
      [table,'A4:B4','overlaps table'],
      [protectedBook,'B4:C4','工作表受保护'],
      [spill,'E10:F10','formula group'],
    ]) {
      await openOffice(file,'.worksheet-grid:not([hidden])');
      await edit();
      await hit('show the Home ribbon','[role=tab][aria-label="开始"]');
      const field = '.worksheet-formula-editing > input:first-child';
      await pressEnter(field,range);
      await verifyRange(field,range);
      const id = await activeDocument();
      const read = async () => (await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content.workbook.sheets[0].merges;
      const before = await host.runtime.dispatch('document.status',{id});
      const merges = await read();
      if(file===table) {
        await until(()=>evaluate(ui('.office-ribbon-body button[aria-label="合并单元格"]:disabled')+'?.title.includes("表格")'),
          'table merge is blocked at the button with an explanation');
      } else {
      await hit('preflight '+range+' in '+file,'.office-ribbon-body button[aria-label="合并单元格"]:not(:disabled)');
      await until(() => evaluate(ui('#notice')+'?.textContent.includes('+JSON.stringify(reason)+')'),file+' reports '+reason);
      }
      assert.deepEqual(await read(),merges);
      assert.equal((await host.runtime.dispatch('document.status',{id})).revision,before.revision);
      await toggleMax(false);
    }
    console.log('XLSX-113: retained anchor and covered contents, hidden rows, cancellation, border and formula undo, native reopen, table, protection and array checks.');
  }
}
