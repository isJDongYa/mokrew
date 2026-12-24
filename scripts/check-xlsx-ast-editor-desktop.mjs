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
import { categorySource, chartAuthoringFixture, valueSource } from './check-xlsx-chart-authoring.mjs';

const ledger = 'xlsx-66-native-ledger-writeback.xlsx';
const formulas = 'xlsx-05-formula-references-and-errors.xlsx';
const worksheetOperations = 'xlsx-85-native-sheet-operations.xlsx';
export const xlsxAstEditorFixtures = [ledger, formulas, chartAuthoringFixture, worksheetOperations];

const worksheet = 'workbook:sheet:1';
const grid = '.worksheet-grid:not([hidden])';
const nameBox = '.worksheet-formula:not([hidden]) > input:first-child';
const formulaField = '.worksheet-formula-editing > .worksheet-formula-input';
const inlineEditor = '.worksheet-editing .worksheet-cell-input';
const undo = '.office-quick-actions button[aria-label="撤销"]:not(:disabled)';

export async function checkXlsxAstEditor(context) {
  const { activeDocument, call, evaluate, gridValue, hit, host, openOffice, passed, pressEnter, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const supports = (selector, label) => until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const nativeRange = async range => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view: 'xlsx-agent-ast', selector: { scope: 'range', sheetId: worksheet, range },
  })).content.xlsx.items;
  const select = async reference => {
    await pressEnter(nameBox, reference);
    await supports(grid + ' td[data-cell=' + JSON.stringify(reference) + '].worksheet-active-cell', 'select ' + reference);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const enableEditing = async () => {
    if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) await hit('enter native XLSX editing', '.document-mode[aria-label="编辑"]');
    await supports(formulaField, 'editable formula bar');
  };
  async function key(name, code) {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: name, code: name, windowsVirtualKeyCode: code });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: name, code: name, windowsVirtualKeyCode: code });
  }
  async function write(address, value) {
    await select(address);
    const original = await status();
    await pressEnter(formulaField, value);
    await until(async () => (await status()).revision > original.revision, 'commit the selected native cell edit');
  }
  const saveEvidence = (fixture, artifact) => {
    if (savedChecklistSamples) copyFileSync(join(project, fixture), join(savedChecklistSamples, artifact));
  };

  await resize(1580, 990);
  await openOffice(ledger, grid);
  const originalLedger = readFileSync(join(project, ledger));
  await enableEditing();
  const source = await nativeRange('A2:A3');
  assert.deepEqual(source.map(cell => [cell.valueKind, cell.value]), [
    ['sharedString', 'Shared calibration label'], ['sharedString', 'Shared calibration label'],
  ]);
  const initial = await status();
  await select('A2');
  await key('F2', 113);
  await supports(inlineEditor, 'open one shared cell for provisional editing');
  await call('Input.insertText', { text: ' draft correction' });
  await until(() => evaluate(ui(inlineEditor) + '?.value.includes("draft correction")'), 'provisional text is actually entered');
  await key('Escape', 27);
  await until(() => evaluate('!' + ui(inlineEditor)), 'cancel the provisional edit');
  await gridValue('Field report', 'A2', 'Shared calibration label');
  await gridValue('Field report', 'A3', 'Shared calibration label');
  assert.equal((await status()).revision, initial.revision);
  assert.deepEqual(await nativeRange('A2:A3'), source);
  await write('A2', 'Initial committed correction');
  await gridValue('Field report', 'A2', 'Initial committed correction');
  await hit('undo the committed shared occurrence edit', undo);
  await gridValue('Field report', 'A2', 'Shared calibration label');
  await gridValue('Field report', 'A3', 'Shared calibration label');
  assert.deepEqual(await nativeRange('A2:A3'), source);
  assert.deepEqual(readFileSync(join(project, ledger)), originalLedger);
  await shot('xlsx-66-restored-shared-occurrences');

  await write('A2', 'Retained calibration label');
  await write('A3', 'Abandoned calibration label');
  await saveDocument();
  assert.equal((await status()).dirty, false);
  await hit('undo the saved second edit before branching', undo);
  await gridValue('Field report', 'A3', 'Shared calibration label');
  assert.equal((await status()).canRedo, true);
  await write('A3', 'Replacement calibration label');
  await gridValue('Field report', 'A2', 'Retained calibration label');
  await gridValue('Field report', 'A3', 'Replacement calibration label');
  const replacement = await status();
  assert.equal(replacement.canRedo, false);
  assert.equal(replacement.dirty, true);
  await saveDocument();
  await reopenSavedOffice(ledger, grid);
  await gridValue('Field report', 'A2', 'Retained calibration label');
  await gridValue('Field report', 'A3', 'Replacement calibration label');
  await shot('xlsx-66-redo-branch-reopened');
  saveEvidence(ledger, 'xlsx-66-ast-editor-replacement-reopened.xlsx');
  passed('XLSX-E510', 'XLSX-E520');
  await toggleMax(false);

  await openOffice(formulas, grid);
  await enableEditing();
  await gridValue('Calculations', 'C4', '55');
  await gridValue('Calculations', 'C7', 'OK');
  await write('C4', '=SUM(Inputs!B4:B6)+1');
  await gridValue('Calculations', 'C4', '56');
  await gridValue('Calculations', 'C7', 'Check');
  const pending = await nativeRange('C4:C7');
  const cached = pending.find(cell => cell.reference === 'C7');
  assert.equal(cached.formula.text, 'IF(C4=B4,"OK","Check")');
  assert.equal(cached.resultSource, 'calculated');
  await saveDocument();
  await reopenSavedOffice(formulas, grid);
  await gridValue('Calculations', 'C4', '56');
  await gridValue('Calculations', 'C7', 'Check');
  const reopened = await nativeRange('C4:C7');
  assert.equal(reopened.find(cell => cell.reference === 'C4').formula.text, 'SUM(Inputs!B4:B6)+1');
  assert.equal(reopened.find(cell => cell.reference === 'C7').formula.text, cached.formula.text);
  assert.equal(reopened.find(cell => cell.reference === 'C7').resultSource, 'part-cache');
  await shot('xlsx-05-native-formula-dependency-reopened');
  saveEvidence(formulas, 'xlsx-05-ast-editor-dependency-reopened.xlsx');
  passed('XLSX-E514');
  await toggleMax(false);

  await openOffice(chartAuthoringFixture, grid);
  await enableEditing();
  const title = 'Identical shipment title';
  const addChart = async row => host.runtime.dispatch('document.command', { id: await activeDocument(), command: {
    kind: 'sheet.addChart', sheetId: worksheet, name: title, title, chartType: 'bar',
    categoriesFormula: categorySource('Column case'), valuesFormula: valueSource('Column case'),
    seriesName: 'Observed shipments', anchor: { kind: 'oneCell', from: { row, column: 5 }, width: 300, height: 180 },
  } });
  const matchingDrawings = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view: 'xlsx-agent-ast', selector: { scope: 'objects', sheetId: worksheet },
  })).content.xlsx.items.filter(item => item.name === title);
  const deleteChart = async drawingId => host.runtime.dispatch('document.command', { id: await activeDocument(),
    command: { kind: 'sheet.deleteDrawing', sheetId: worksheet, drawingId },
  });
  const matchingCanvases = grid + ' canvas[aria-label=' + JSON.stringify(title) + ']';
  const paint = () => until(() => evaluate(
    'Array.from(document.querySelectorAll(' + JSON.stringify(matchingCanvases) + ')).filter(node => node.getBoundingClientRect().width >= 285).length === 2'),
  'both same-name chart siblings paint independently');
  await addChart(3);
  const originalChart = (await matchingDrawings())[0];
  assert.equal(originalChart.anchor.from.row, 3);
  await addChart(14);
  const siblings = await matchingDrawings();
  assert.deepEqual(siblings.map(item => item.anchor.from.row), [3, 14]);
  assert.equal(siblings[0].id, originalChart.id);
  assert.notEqual(siblings[0].id, siblings[1].id);
  await paint();
  await deleteChart(siblings[1].id);
  const oneChart = () => until(() => evaluate('document.querySelectorAll(' + JSON.stringify(matchingCanvases) + ').length === 1'),
    'only the surviving same-name chart is rendered');
  await oneChart();
  await addChart(14);
  const abandoned = (await matchingDrawings())[1];
  assert.notEqual(abandoned.id, siblings[1].id);
  await paint();
  await hit('undo the replacement chart before the new branch', undo);
  await oneChart();
  await addChart(14);
  const replacementDrawings = await matchingDrawings();
  assert.equal(replacementDrawings[0].id, originalChart.id);
  for (const stale of [siblings[1], abandoned]) {
    assert.notEqual(replacementDrawings[1].id, stale.id);
    await assert.rejects(deleteChart(stale.id), /drawing was not found/u);
  }
  await paint();
  await saveDocument();
  await reopenSavedOffice(chartAuthoringFixture, grid);
  assert.deepEqual(await matchingDrawings(), replacementDrawings);
  await paint();
  await shot('xlsx-74-same-name-chart-identities-reopened');
  saveEvidence(chartAuthoringFixture, 'xlsx-74-same-name-chart-identities-reopened.xlsx');
  await enableEditing();
  for (const stale of [siblings[1], abandoned]) {
    await assert.rejects(deleteChart(stale.id), /drawing was not found/u);
  }
  await paint();
  passed('XLSX-A002');
  console.log('Desktop verified retired chart identities for XLSX-A008');
  await toggleMax(false);

  await openOffice(worksheetOperations, grid);
  await enableEditing();
  const retiredTab = '.worksheet-tab[aria-label="Retired"]';
  const selectAst = async selector => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'xlsx-agent-ast', selector,
  })).content.xlsx;
  const retiredSheet = async () => {
    const { id, partPath } = (await selectAst({ scope: 'overview' })).items.find(item => item.name === 'Retired');
    return { id, partPath };
  };
  const originalSheet = await retiredSheet();
  await evaluate(ui(retiredTab) + ".dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}))");
  await hit('remove the original worksheet', '[role=menuitem][aria-label="删除工作表"]');
  await hit('confirm removing the original worksheet','.sheet-tab-dialog[open] button[aria-label="删除"]');
  await until(() => evaluate('!' + ui(retiredTab)), 'the old worksheet tab is removed from rendering');
  await gridValue('Linked summary', 'B2', '#REF!');
  const addSameName = async () => {
    await evaluate(ui('.worksheet-new-tab')+'.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true}))');
    const input = '.form-popover input[aria-label="工作表名"]';
    await supports(input, 'worksheet name field is visible');
    await evaluate("(() => { const input = " + ui(input) + "; input.value = 'Retired'; "
      + "input.dispatchEvent(new Event('input',{bubbles:true})); })()");
    await hit('confirm worksheet creation', '.form-popover button[type=submit]:not(:disabled)');
    await supports(retiredTab, 'same-name worksheet is rendered');
    return retiredSheet();
  };
  const abandonedSheet = await addSameName();
  assert.notEqual(abandonedSheet.id, originalSheet.id);
  await hit('undo the first same-name worksheet', undo);
  await until(() => evaluate('!' + ui(retiredTab)), 'undo removes the new worksheet');
  const replacementSheet = await addSameName();
  for (const stale of [originalSheet, abandonedSheet]) {
    assert.notEqual(replacementSheet.id, stale.id);
    assert.notEqual(replacementSheet.partPath, stale.partPath);
    await assert.rejects(selectAst({ scope: 'cell', sheetId: stale.id, cell: 'A1' }), /没有工作表/u);
  }
  await hit('select the replacement worksheet', retiredTab);
  await supports(retiredTab + '[aria-selected=true]', 'replacement worksheet is selected before cell editing');
  await write('A1', 'Visible replacement sheet');
  await gridValue('Retired', 'A1', 'Visible replacement sheet');
  await saveDocument();
  await reopenSavedOffice(worksheetOperations, grid);
  await gridValue('Linked summary', 'B2', '#REF!');
  await gridValue('Retired', 'A1', 'Visible replacement sheet');
  assert.deepEqual(await retiredSheet(), replacementSheet);
  for (const stale of [originalSheet, abandonedSheet]) {
    await assert.rejects(selectAst({ scope: 'cell', sheetId: stale.id, cell: 'A1' }), /没有工作表/u);
  }
  await shot('xlsx-85-worksheet-identities-reopened');
  saveEvidence(worksheetOperations, 'xlsx-85-desktop-worksheet-identities-reopened.xlsx');
  console.log('Desktop verified retired worksheet identities for XLSX-A008');
  await toggleMax(false);
}
