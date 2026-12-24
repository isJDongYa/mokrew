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
import { checkVisibleSelection } from './check-xlsx-name-box-desktop.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const wholeColumn = 'xlsx-10-formula-auditing.xlsx';
const axis = 'xlsx-124-native-axis-interoperability.xlsx';
const printing = 'xlsx-126-native-print-title-interoperability.xlsx';
export const xlsxFinalInteropFixtures = [wholeColumn, axis, printing];

const grid = '.worksheet-grid:not([hidden])';
const formula = '.worksheet-formula:not([hidden])';
const nameBox = formula + ' > input:first-child';
const expression = formula + ' > .worksheet-formula-input';
const modal = 'dialog.sheet-page-setup[open]';
const printControls = '.worksheet-print-controls:not([hidden])';
const pageInput = printControls + ' input[type="number"]';
const toolbar = '.document-ribbon:not([hidden])';
const button = (container, label) => container + ' button[aria-label=' + JSON.stringify(label) + ']';
const menuItem = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const tab = name => '.worksheet-tab[aria-label=' + JSON.stringify(name) + ']';

const axisFormulas = [
  ['B2', "'Load Map'!C5", '12'],
  ['B3', "'Load Map'!$D$6", '5'],
  ['B4', "SUM('Load Map'!C5:D7)", '57'],
  ['B5', "'Load Map'!I11", '19'],
  ['B6', "'Load Map'!C8", '3'],
  ['B7', "'Load Map'!F6", '6'],
];
const wholeFormula = "SUM('Q2 data'!$B:$B)";
const workbookSheet = (book, name) => book.ast().workbook.sheets.find(sheet => sheet.name === name).id;

export async function checkXlsxFinalInterop({ openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until, shot,
  hit, resize, toggleMax, project, savedChecklistSamples, host, pressEnter, valueOf, ui, gridValue, tree, mouseClick, passed }) {
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const wait = (selector, message) => until(() => evaluate('Boolean(' + ui(selector) + ')'), message);
  const read = name => createXlsxDocumentSession(name, readFileSync(join(project, name)));
  const archive = (name, filename) => {
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, filename));
  };
  const edit = async () => {
    await hit('enter native worksheet editing', 'button.document-mode[aria-label="编辑"]');
    await wait('.worksheet-formula-editing', 'the native worksheet editing controls appear');
  };
  const selectSheet = async name => {
    await hit('open worksheet ' + name, tab(name));
    await until(() => evaluate(ui(tab(name)) + '?.getAttribute("aria-selected") === "true"'), name + ' is active');
  };
  const select = async (reference, active = reference) => {
    await until(() => evaluate(`new Promise(resolve => {
      const target = ${ui(nameBox)};
      requestAnimationFrame(() => requestAnimationFrame(() =>
        resolve(target?.isConnected && target === ${ui(nameBox)} && target.getBoundingClientRect().width > 0)));
    })`), 'the displayed worksheet name box is ready');
    await pressEnter(nameBox, reference);
    await wait(cell(active) + '.worksheet-active-cell', 'the actual grid selects ' + reference);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  const clickReady = async (selector, message) => {
    await until(() => evaluate(`(() => {
      const node = ${ui(selector)};
      if (!node?.isConnected || node.closest('.menu')?.getAnimations().some(animation => animation.playState === 'running')) return false;
      const point = node.getBoundingClientRect();
      return node.contains(document.elementFromPoint(point.left + point.width / 2, point.top + point.height / 2));
    })()`), message);
    await mouseClick(selector);
  };
  const chooseMenu = async (label, item) => {
    await clickReady(button(toolbar, label) + ':not(:disabled)', 'open ' + label);
    await clickReady(menuItem(item) + ':not([disabled]):not([aria-disabled="true"])', 'choose ' + item);
  };
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const workbench = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.workbook;
  const enabledTab = label => toolbar + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const closeDock = async () => {
    await toggleMax(false);
    await until(() => evaluate('document.querySelectorAll(".dock").length > 1'), 'the workspace file tree is visible');
  };

  async function changeAxis(command, movedValue) {
    const before = await status();
    try {
      await chooseMenu('插入与删除', command);
      await until(async () => (await status()).revision > before.revision, 'apply the native ' + command + ' edit');
      await gridValue('Load Map', movedValue, '12');
    } catch (cause) {
      const current = await status();
      const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'grid',
        sheet: 'workbook:sheet:1', rowStart: 3, rowCount: 4, columnStart: 1, columnCount: 3 });
      await shot('xlsx-124-axis-edit-failed');
      throw new Error(command + ' at ' + await evaluate(ui(nameBox) + '?.value') + ', revision '
        + before.revision + ' → ' + current.revision + ', native grid '
        + JSON.stringify(content.rows.flatMap(row => row.cells.map(cell => [cell.ref, cell.value]))), { cause });
    }
  }

  async function verifyAxisFormulas() {
    await gridValue('Checks', 'B2', '12');
    for (const [address, source, display] of axisFormulas) {
      await gridValue('Checks', address, display);
      await select(address);
      assert.equal(await evaluate(ui(expression) + '.value'), '=' + source);
    }
  }

  const requested = process.env.MOKREW_XLSX_FINAL_INTEROP_CASE;
  assert.ok(!requested || ['axis', 'printing', 'wholeColumn'].includes(requested));
  await resize(1700, 1000);
  if (!requested || requested === 'axis') {
    await openOffice(axis, grid);
    await gridValue('Checks', 'B2', '12');
    await select('B2');
    assert.equal(await evaluate(ui(expression) + '.value'), "='Load Map'!B4");
    await edit();
    await selectSheet('Load Map');
    await hit('show Home commands', enabledTab('开始'));
    await select('H12:I13', 'H12');
    await checkVisibleSelection({evaluate,ui,until},'H12',['H12','I12','H13','I13']);
    await chooseMenu('合并选项', '合并单元格');
    await wait(cell('H12') + '[rowspan="2"][colspan="2"]', 'H12:I13 is rendered as one merged cell');
    await shot('xlsx-124-axis-interop-merged');
    await chooseMenu('合并选项', '取消合并');
    await wait(cell('I13'), 'the merged region splits into individual cells again');
    await select('A4');
    await changeAxis('插入行', 'B5');
    await gridValue('Load Map', 'A3', 'Valve');
    await gridValue('Load Map', 'A4', '');
    await select('B2');
    await changeAxis('插入列', 'C5');
    await gridValue('Load Map', 'C3', 'Open');
    await verifyAxisFormulas();
    await saveDocument();
    await reopenSavedOffice(axis, grid);
    await verifyAxisFormulas();
    const nativeAxis = read(axis);
    try {
      const checks = nativeAxis.readWorkbookView({ view: 'grid', sheet: workbookSheet(nativeAxis, 'Checks'),
        rowStart: 2, rowCount: 6, columnStart: 2, columnCount: 1 });
      assert.deepEqual(checks.rows.flatMap(row => row.cells.map(item => [item.ref, item.formula, item.value])), axisFormulas);
      assert.equal(nativeAxis.ast().worksheets.get(workbookSheet(nativeAxis, 'Load Map')).mergedRanges
        .some(item => item.reference === 'H12:I13'), false);
    } finally { nativeAxis.close() }
    archive(axis, 'xlsx-124-axis-formulas-desktop.xlsx');
    await shot('xlsx-124-axis-formulas-reopened');
    console.log('Mokrew desktop source for XLSX-V024 verified: merge and split, native row and column changes, six saved formula references');
    await closeDock();
  }

  if (!requested || requested === 'printing') {
    await openOffice(printing, grid);
    const originalTitle = "'Dispatch register'!$1:$1";
    const updatedTitle = "'Dispatch register'!$1:$2";
    assert.equal((await workbench()).sheets[0].printTitles, originalTitle);
    await edit();
    await hit('show Page Layout commands', toolbar + ' [data-office-tab=layout]');
    await hit('configure the workbook print titles', button(toolbar, '打印标题') + ':not(:disabled)');
    const rowRange = modal + ' input[aria-label="顶端标题行"]';
    await wait(rowRange, 'the print-title editor is mounted');
    assert.equal(await evaluate(ui(rowRange) + '.value'), '$1:$1');
    const prior = (await status()).revision;
    await valueOf(rowRange, '$1:$2');
    await evaluate(ui(rowRange) + '.dispatchEvent(new Event("input",{bubbles:true}))');
    await hit('save both title rows', button(modal, '确定'));
    await until(() => evaluate('!' + ui(modal)), 'the page setup dialog closes');
    await until(async () => (await status()).revision > prior && (await workbench()).sheets[0].printTitles === updatedTitle,
      'rows 1 and 2 are now the native print title');
    await saveDocument();
    await reopenSavedOffice(printing, grid);
    assert.equal((await workbench()).sheets[0].printTitles, updatedTitle);
    await hit('open the saved worksheet print view', button('.worksheet-grid-controls:not([hidden])', '打印预览'));
    await hit('use the single-page print view', button(printControls, '单页查看'));
    const reopenedPrint = read(printing);
    try {
      const sheetId = workbookSheet(reopenedPrint, 'Dispatch register');
      for (let page = 1; page <= 6; page++) {
        const model = reopenedPrint.readWorkbookView({ view: 'print', sheet: sheetId, page });
        assert.equal(model.count, 6);
        assert.deepEqual(model.rows.slice(0, 2).map(row => row.index), [1, 2]);
        await valueOf(pageInput, String(page));
        const paper = '.worksheet-print:not([hidden]) .sheet-paper[data-document-page="' + page + '"] .sheet-paper-grid tbody';
        await until(() => evaluate(`Boolean(${ui(paper)}) && ${ui(pageInput)}?.value === ${JSON.stringify(String(page))}`),
          'the reopened print view paints page ' + page);
        assert.equal(await evaluate(ui(pageInput) + '.max'), '6');
        const titles = await evaluate(`[...${ui(paper)}.rows].slice(0, 2).map(row => [...row.querySelectorAll('td[title]')]
          .map(cell => [Number(cell.title.match(/\\d+$/u)?.[0]), cell.textContent.trim()]))`);
        for (let row = 0; row < 2; row++) {
          assert.ok(titles[row].length && titles[row].every(([index]) => index === row + 1), JSON.stringify(titles));
          assert.ok(titles[row].some(([, text]) => text), JSON.stringify(titles));
        }
        await shot('xlsx-126-reopened-print-page-' + page);
      }
    } finally { reopenedPrint.close() }
    archive(printing, 'xlsx-126-print-title-desktop.xlsx');
    console.log('Mokrew desktop source for XLSX-V028 verified: print-title rows 1 and 2 survive and are displayed on six saved pages');
    await closeDock();
  }

  if (!requested || requested === 'wholeColumn') {
    await openOffice(wholeColumn, grid);
    await edit();
    await hit('show formula commands', enabledTab('公式'));
    await hit('calculate the original whole-column formula', button(toolbar, '计算工作簿') + ':not(:disabled)');
    await gridValue('Reference audit', 'B5', '20');
    await select('B5');
    assert.equal(await evaluate(ui(expression) + '.value'), '=' + wholeFormula);
    await selectSheet('Q2 data');
    await select('B70000');
    await pressEnter(expression, '23');
    await gridValue('Q2 data', 'B70000', '23');
    await gridValue('Reference audit', 'B5', '43');
    await select('B5');
    assert.equal(await evaluate(ui(expression) + '.value'), '=' + wholeFormula);
    await saveDocument();
    await reopenSavedOffice(wholeColumn, grid);
    await gridValue('Reference audit', 'B5', '43');
    await select('B5');
    assert.equal(await evaluate(ui(expression) + '.value'), '=' + wholeFormula);
    await shot('xlsx-10-whole-column-expanded-reopened');
    await selectSheet('Q2 data');
    await select('B70000');
    await gridValue('Q2 data', 'B70000', '23');
    await shot('xlsx-10-whole-column-reopened-source');
    const nativeWhole = read(wholeColumn);
    try {
      const nativeSource = nativeWhole.readWorkbookView({ view: 'grid', sheet: workbookSheet(nativeWhole, 'Q2 data'),
        rowStart: 70000, rowCount: 1, columnStart: 2, columnCount: 1 });
      assert.equal(nativeSource.rows[0].cells[0].ref, 'B70000');
      assert.equal(nativeSource.rows[0].cells[0].rawValue, '23');
      const nativeFormula = nativeWhole.readWorkbookView({ view: 'grid', sheet: workbookSheet(nativeWhole, 'Reference audit'),
        rowStart: 5, rowCount: 1, columnStart: 2, columnCount: 1 }).rows[0].cells[0];
      assert.equal(nativeFormula.formula, wholeFormula);
      assert.equal(nativeFormula.value, '43');
    } finally { nativeWhole.close() }
    archive(wholeColumn, 'xlsx-10-whole-column-expanded-reopened.xlsx');
    passed('XLSX-V018');
  }
}
