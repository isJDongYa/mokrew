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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixture = 'xlsx-66-native-ledger-writeback.xlsx';
const sparse = 'xlsx-134-sparse-authored-dimension.xlsx';
export const xlsxNativeWritebackFixtures = [fixture, sparse];
const cell = ref => `.worksheet-window td[data-cell="${ref}"]`;
const formula = '.worksheet-formula-editing > .worksheet-formula-input';
const nameBox = '.worksheet-formula > input:first-child';
const ribbon = label => '.document-ribbon [data-office-command="' + label + '"]:not(:disabled)';
const tab = label => '.document-ribbon-tabs [role=tab][aria-label="' + label + '"]';

export async function checkXlsxNativeWriteback({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until,
  gridValue, project, host, tree, ui, hit, call, valueOf, pressEnter, waitForForm, resize, shot, passed, savedChecklistSamples, toggleMax }) {
  const directory = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(directory, 'session.js')).href);
  const { calculateXlsxModel } = await import(pathToFileURL(join(directory, 'spreadsheet/formulaCalculation.js')).href);
  const path = join(project, fixture);
  const source = readFileSync(path);
  const open = input => createXlsxDocumentSession(path, input);
  const initial = open(source);
  const ast = initial.ast();
  const [field, totals] = ast.workbook.sheets;
  const model = (session, sheet) => session.ast().worksheets.get(sheet.id);
  const nativeCell = (session, sheet, ref) => model(session, sheet).cells.find(entry => entry.reference === ref);
  const sourceFlags = ast.workbook.calculation;
  assert.deepEqual(ast.parseDiagnostics, []);
  assert.deepEqual([sourceFlags.calculationId,sourceFlags.mode,sourceFlags.fullCalculationOnLoad,sourceFlags.calculateOnSave,sourceFlags.calculationCompleted],
    [191029,'manual',false,false,true]);
  assert.deepEqual([sourceFlags.iterate,sourceFlags.iterationCount,sourceFlags.iterationDelta,sourceFlags.fullPrecision], [true,9,.0025,false]);
  const chain = ast.workbook.calculationChain;
  assert.equal(chain.partPath, 'xl/calc/calibration-chain.xml');
  assert.deepEqual(chain.cells.map(({ sheetId,cell }) => [sheetId,cell]), [[field.id,'J3'],[field.id,'I3'],[totals.id,'B4']]);
  assert.deepEqual(['A2','A3'].map(ref => nativeCell(initial,field,ref).content), [{kind:'sharedString',index:0},{kind:'sharedString',index:0}]);
  assert.equal(nativeCell(initial,field,'K3').styleIndex, 4);
  assert.equal(nativeCell(initial,field,'K3').content, undefined);
  assert.equal(nativeCell(initial,field,'L3'), undefined);
  const calculated = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings);
  assert.deepEqual(calculated.dependencies(field.id,'I3'), [field.id + '!C3']);
  assert.ok(calculated.affectedBy([[field.id,'C3']]).includes(totals.id + '!B4'));
  assert.deepEqual(calculated.value(field.id,'J3'), { kind:'number', value:2 });
  assert.deepEqual(calculated.value(totals.id,'B4'), { kind:'number', value:279 });

  await resize(1660, 950);
  await openOffice(fixture, cell('A2'));
  await gridValue('Field report','A2','Shared calibration label');
  await gridValue('Field report','A3','Shared calibration label');
  await hit('edit native ledger', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(formula) + ')'), 'native worksheet editor');
  await hit('open formulas ribbon', tab('公式'));
  assert.equal(await evaluate(ui(ribbon('计算方式')) + '.value'), 'manual');
  const runtime = async (action, payload) => host.runtime.dispatch(action, { id: await activeDocument(), ...payload });
  const mutate = async (go,label) => {
    const revision = (await runtime('document.status')).revision;
    await go();
    await until(async () => (await runtime('document.status')).revision > revision, label);
  };
  const select = async ref => {
    await pressEnter(nameBox,ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'active ' + ref);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  await select('A2');
  await mutate(() => pressEnter(formula,'Corrected calibration label'),'one shared occurrence edited');
  await gridValue('Field report','A2','Corrected calibration label');
  await gridValue('Field report','A3','Shared calibration label');
  await hit('reopen Home tab', tab('开始'));
  await mutate(async () => {
    // The current workbook exposes rename in the worksheet tab's context menu.
    const sheetTab = '.worksheet-tab[aria-label="Field report"]';
    await until(() => evaluate('Boolean(' + ui(sheetTab) + ')'), 'visible source worksheet');
    const point = await evaluate(`(() => {
      const rect = ${ui(sheetTab)}.getBoundingClientRect();
      return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
    })()`);
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...point, button:'right', buttons:2, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...point, button:'right', clickCount:1 });
    await hit('rename worksheet', '[role=menuitem][aria-label="重命名"]:not(:disabled)');
    const fieldName = '.form-popover form input:not([type=hidden])';
    await until(() => evaluate(ui(fieldName) + '?.value === "Field report"'), 'name of the selected worksheet');
    await valueOf(fieldName, 'Calibration Log');
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  }, 'sheet renamed with workbook links');
  await gridValue('Calibration Log','A3','Shared calibration label');
  await select('A3');
  await mutate(async () => {
    await hit('row insertion command', ribbon('插入与删除'));
    await hit('insert a row above the active cell', '[role=menuitem][aria-label="插入行"]:not(:disabled)');
  }, 'worksheet rows and local name rebased');
  await gridValue('Calibration Log','A4','Shared calibration label');
  const history = async label => mutate(() => hit(label,
    '.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)'), 'ledger ' + label);
  await history('撤销');
  await gridValue('Calibration Log','A3','Shared calibration label');
  await history('重做');
  await gridValue('Calibration Log','A4','Shared calibration label');
  await gridValue('Calibration Log','A2','Corrected calibration label');
  await pressEnter(nameBox,'AnchorOnField');
  await until(() => evaluate('Boolean(' + ui(cell('A4') + '.worksheet-active-cell') + ')'), 'shifted local name selects A4');
  await pressEnter(nameBox,'CalibrationWindow');
  await until(() => evaluate(ui(cell('C6')) + '?.getAttribute("aria-selected") === "true"'), 'global named range includes shifted endpoint');
  await select('K4');
  await until(() => evaluate('Boolean(' + ui(cell('L4')) + ')'), 'unstyled neighboring empty cell is painted');
  assert.equal(await evaluate('getComputedStyle(' + ui(cell('K4')) + ').backgroundColor'), 'rgb(33, 71, 92)');
  assert.notEqual(await evaluate('getComputedStyle(' + ui(cell('L4')) + ').backgroundColor'), 'rgb(33, 71, 92)');
  await hit('formulas controls', tab('公式'));
  assert.equal(await evaluate(ui(ribbon('计算方式')) + '.value'), 'manual');
  await mutate(() => hit('recalculate workbook through normal entry point', ribbon('计算工作簿')), 'native recalculation writes the new formula cache');
  await select('I4');
  await gridValue('Calibration Log','I4','254');
  await select('J4');
  await gridValue('Calibration Log','J4','2');
  await gridValue('Daily totals','B4','279');
  await mutate(() => valueOf(ribbon('计算方式'),'auto'), 'automatic calculation selection persisted');
  await shot('xlsx-66-rebuilt-cross-sheet-dependencies');
  await saveDocument();
  const written = readFileSync(path);
  const after = open(written);
  const workbook = after.ast().workbook;
  assert.deepEqual(after.ast().parseDiagnostics, []);
  assert.equal(workbook.sheets[0].name, 'Calibration Log');
  const lookup = name => workbook.definedNames.find(item => item.name === name);
  assert.equal(lookup('CalibrationWindow').formula, "'Calibration Log'!$C$2:$C$6");
  assert.deepEqual([lookup('AnchorOnField').scope.sheetId,lookup('AnchorOnField').formula],[field.id,'$A$4']);
  assert.deepEqual([lookup('AnchorOnTotals').scope.sheetId,lookup('AnchorOnTotals').formula],[totals.id,'$A$3']);
  assert.equal(nativeCell(after,totals,'B4').formula.text,"SUM(B2:B3)+'Calibration Log'!I4");
  assert.equal(nativeCell(after,totals,'B4').content.value,279);
  assert.ok(nativeCell(after,field,'A2').content.kind === 'inlineString');
  assert.deepEqual(nativeCell(after,field,'A4').content, {kind:'sharedString',index:0});
  assert.equal(nativeCell(after,field,'K4').styleIndex,4);
  assert.equal(nativeCell(after,field,'L4'),undefined);
  assert.equal(workbook.calculation.mode,'auto');
  assert.equal(workbook.calculation.iterationCount,9);
  assert.equal(workbook.calculation.iterationDelta,.0025);
  assert.equal(workbook.calculation.fullPrecision,false);
  assert.equal(workbook.calculationChain,undefined);
  assert.equal(workbook.calculation.fullCalculationOnLoad,true);
  assert.equal(workbook.calculation.forceFullCalculation,true);
  const recalculated = [];
  after.apply({kind:'workbook.recalculate'});
  for (const [owner,reference,expected] of [[field,'I4',254],[field,'J4',2],[totals,'B4',279]]) {
    const item = nativeCell(after,owner,reference);
    assert.equal(item.content.value,expected);
    recalculated.push({sheet:owner.id,reference,formula:item.formula.text,value:item.content.value});
  }
  const beforeZip = unzipSync(source);
  const afterZip = unzipSync(written);
  assert.equal(afterZip[chain.partPath],undefined);
  assert.doesNotMatch(Buffer.from(afterZip['xl/_rels/workbook.xml.rels']).toString(), /calibration-chain\.xml/u);
  assert.equal(after.ast().sharedStrings.length, 1);
  assert.equal(after.ast().sharedStrings[0].text, 'Shared calibration label');
  assert.deepEqual(afterZip['xl/styles.xml'],beforeZip['xl/styles.xml']);
  const direct = open(source);
  const renamed = direct.apply({kind:'workbook.renameSheet',sheetId:field.id,name:'Calibration Log'});
  const adjusted = direct.apply({kind:'sheet.insertRows',sheetId:field.id,beforeRow:3,count:1});
  assert.deepEqual(renamed.changedNodeIds,[`xlsx:worksheet:${field.id}`]);
  assert.deepEqual(adjusted.changedNodeIds,[`xlsx:worksheet:${field.id}:grid`]);
  assert.equal(nativeCell(after,field,'I4').formula.text,'SUM(C4*2)');
  await reopenSavedOffice(fixture,cell('B4'));
  await gridValue('Daily totals','B4','279');
  await hit('return to the ledger after reopening','.worksheet-tab[aria-label="Calibration Log"]');
  // Relative column widths can leave A outside the virtual window after a jump to J.
  await select('A2');
  await gridValue('Calibration Log','A2','Corrected calibration label');
  await gridValue('Calibration Log','A4','Shared calibration label');
  await select('J4');
  await gridValue('Calibration Log','J4','2');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-66-native-ledger-writeback-reopened.xlsx'));
  passed('XLSX-P204','XLSX-P205','XLSX-P206','XLSX-P207','XLSX-P208','XLSX-P210','XLSX-P212','XLSX-P213',
    'XLSX-E320','XLSX-E321','XLSX-E323','XLSX-V009','XLSX-V010','XLSX-V011');

  const sparsePath = join(project, sparse);
  const sparseSource = readFileSync(sparsePath);
  const sparseModel = bytes => [...createXlsxDocumentSession(sparsePath, bytes).ast().worksheets.values()][0];
  const last = 'XFD1048576';
  await toggleMax(false);
  await openOffice(sparse,cell('A4'));
  assert.equal(sparseModel(sparseSource).dimension.reference, 'A1:F30');
  await hit('edit a value independently of the declared dimension', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(formula) + ')'), 'editable sparse worksheet');
  await select('A4');
  await mutate(() => pressEnter(formula,'Updated origin marker'),'edit a cell at an existing coordinate');
  await until(() => evaluate(ui(cell('A4')) + '?.textContent.trim() === "Updated origin marker"'), 'paint the edited origin marker');
  await saveDocument();
  const sparseWritten = readFileSync(sparsePath);
  assert.equal(sparseModel(sparseWritten).dimension.reference, 'A1:F30');
  assert.equal(sparseModel(sparseWritten).cells.find(item=>item.reference===last).content.value.text,'SPARSE END / XFD1048576');
  await reopenSavedOffice(sparse,cell('A4'));
  await until(() => evaluate(ui(cell('A4')) + '?.textContent.trim() === "Updated origin marker"'), 'paint the committed origin marker after reopening');
  await select(last);
  await until(() => evaluate(ui(cell(last)) + '?.textContent.includes("SPARSE END / XFD1048576")'), 'paint the distant authored cell after reopening');
  await select('K500000');
  await until(() => evaluate(ui(cell('K500000')) + '?.textContent.trim() === ""'), 'empty interior window');
  const reader = createXlsxDocumentSession(sparsePath,sparseWritten,{preview:false});
  const sheetId = reader.ast().workbook.sheets[0].id;
  const book = reader.ast();
  const window = reader.readWorkbookPage({sheetId,rowStart:500000,columnStart:8000,rowCount:200,columnCount:120});
  assert.equal(window.returnedCells,0);
  assert.equal(window.rows.length,0);
  assert.equal(reader.ast(),book);
  const refs = book.worksheets.get(sheetId).cells.map(c => c.reference);
  assert.ok(refs.includes('A1') && refs.includes(last));
  assert.equal(window.totalMaterializedCells,refs.length);
  reader.apply({kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:'Second save'});
  const next = reader.serialize();
  reader.close();
  const rowIds = bytes => [...Buffer.from(unzipSync(bytes)['xl/worksheets/sheet1.xml']).toString()
    .matchAll(/<(?:[\w.-]+:)?row\b[^>]*\br="(\d+)"/gu)].map(match=>Number(match[1]));
  const rows = rowIds(next);
  assert.ok(rows.includes(1) && rows.includes(1048576));
  assert.deepEqual(rows,rowIds(sparseWritten));
  assert.deepEqual(rows,rowIds(sparseSource));
  const again = createXlsxDocumentSession(sparsePath,next,{preview:false});
  assert.deepEqual(again.ast().worksheets.get(sheetId).cells.map(c=>c.reference),refs);
  again.close();
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,'sparse-next.xlsx'),next);
    writeFileSync(join(savedChecklistSamples,'writeback.json'),JSON.stringify({
      previousChain:chain.partPath, removed:true, recalculated, rows, window, count:refs.length,
    },null,2)+'\n');
  }
  await select(last);
  await shot('xlsx-134-authored-dimension-reopened');
  if (savedChecklistSamples) copyFileSync(sparsePath,join(savedChecklistSamples,'xlsx-134-authored-dimension-reopened.xlsx'));
  passed('XLSX-P089','XLSX-P090');
}
