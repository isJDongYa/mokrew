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
import { copyFileSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { arrayExpression,arrayResults,formulaGroupFixture,sharedExpression,sharedResults,verifyFormulaGroups } from './check-xlsx-formula-groups.mjs';

const formulaAuditFixture = 'xlsx-10-formula-auditing.xlsx';
export const xlsxFormulaGroupFixtures=[formulaGroupFixture, formulaAuditFixture];
const grid='.worksheet-grid:not([hidden])';
const ribbon='.document-ribbon:not([hidden])';
const panel='.sheet-formula-group[role=dialog]';
const sheet='Grouped formulas';
const sel=(part,label)=>part+'[aria-label='+JSON.stringify(label)+']';
export async function checkXlsxFormulaGroups({openOffice,reopenSavedOffice,saveDocument,evaluate,until,activeDocument,host,
  tree,project,gridValue,pressEnter,hit,ui,valueOf,resize,shot,passed,savedChecklistSamples,toggleMax,mouseClick,call}) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path=join(project,formulaGroupFixture);
  const select=(ref)=>pressEnter('.worksheet-formula > input:first-child',ref);
  const edit=async()=>{
    if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) await hit('open spreadsheet edit mode','.document-mode[aria-label="编辑"]');
  };
  const formulas=()=>hit('select the formulas ribbon',sel(ribbon+' [role=tab]','公式'));
  const value=(ref,expected)=>gridValue(sheet,ref,expected);
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const sourceFormula=sel(panel+' textarea','源公式');
  const resultRange=sel(panel+' input','原生结果区域');
  async function group(ref,kind) {
    await select(ref);
    await until(()=>evaluate('Boolean('+ui(grid+' td[data-cell='+JSON.stringify(ref)+'].worksheet-active-cell')+')'),
      'select real formula member '+ref);
    await hit('open the existing native formula group',sel(ribbon+' button','编辑公式组'));
    await until(()=>evaluate(ui(panel)+'?.dataset.formulaGroup==='+JSON.stringify(kind)),
      'load the active group with its real XML master');
  }
  async function fill(expression,range) {
    const before=await revision();
    await valueOf(sourceFormula,'='+expression);
    if(range) await valueOf(resultRange,range);
    await hit('save the edited formula group source',sel(panel+' button:not(:disabled)','保存公式组'));
    await until(async()=>await revision()>before && await evaluate('!'+ui(panel)),'native group edit commits');
  }

  await resize(1790,965);
  await openOffice(formulaGroupFixture,grid);
  await value('A1','Shared and array groups');
  await value('E5','10.00');
  await edit();
  await formulas();
  await group('E5','shared');
  assert.equal(await evaluate(ui(sourceFormula)+'.value'),'=A3+10');
  assert.equal(await evaluate(ui(resultRange)+'.value'),'D3:E5');
  assert.equal(await evaluate(ui(resultRange)+'.readOnly'),true);
  await fill(sharedExpression);
  for(const [ref,data] of Object.entries(sharedResults)) await value(ref,data.toFixed(2));
  await history('撤销');
  await value('E5','10.00');
  await history('重做');
  for(const [ref,data] of Object.entries(sharedResults)) await value(ref,data.toFixed(2));

  const arrayBefore=await value('I4');
  const arrayRevision=await revision();
  await select('I4');
  await call('Input.insertText',{text:'99'});
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await until(()=>evaluate(ui('#notice')+'?.textContent.match(/array|数组|group|公式组/iu)'),'direct input into a traditional array member is rejected');
  assert.equal(await revision(),arrayRevision);
  await value('I4',arrayBefore);
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await group('I4','array');
  assert.equal(await evaluate(ui(sourceFormula)+'.value'),'=TRANSPOSE(A8:B9)');
  await valueOf(sourceFormula,'='+arrayExpression);
  await valueOf(resultRange,'H3:I6');
  await hit('attempt to grow across an occupied cell',sel(panel+' button:not(:disabled)','保存公式组'));
  await until(()=>evaluate(ui(panel+' [role=status]')+'?.textContent.includes("覆盖")'),'an occupied cell blocks a group resize');
  assert.equal(await revision(),arrayRevision);
  await hit('cancel the rejected plan',sel(panel+' button','关闭'));
  await value('I4',arrayBefore);
  await value('I6','911');
  await group('I4','array');
  await fill(arrayExpression,'H3:I5');
  for(const [ref,data] of Object.entries(arrayResults)) await value(ref,String(data));
  await value('I6','911');
  await history('撤销');
  await value('I4',arrayBefore);
  await value('I6','911');
  await history('重做');
  for(const [ref,data] of Object.entries(arrayResults)) await value(ref,String(data));
  await shot('xlsx-109-native-formula-groups-recalculated');
  await saveDocument();
  const bytes=readFileSync(path), native=open(path,bytes);
  verifyFormulaGroups(native,bytes);
  native.close();

  await reopenSavedOffice(formulaGroupFixture,grid);
  await value('E3','14.00');
  await value('E5','38.00');
  await value('H5','5');
  await value('I5','6');
  await edit();
  await formulas();
  await group('I5','array');
  assert.equal(await evaluate(ui(sourceFormula)+'.value'),'='+arrayExpression);
  assert.equal(await evaluate(ui(resultRange)+'.value'),'H3:I5');
  await shot('xlsx-109-native-array-source-reopened');
  await hit('close formula editor',sel(panel+' button','关闭'));
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-109-desktop-groups-reopened.xlsx'));
  passed('XLSX-E166','XLSX-E167','XLSX-V017');
  console.log('XLSX-053: direct partial edit rejection, blocked extent and cancellation, shared and classic array transactions, undo/redo and native reopen checked.');

  const auditPath = join(project, formulaAuditFixture);
  const auditName = 'Reference audit';
  const auditId = 'workbook:sheet:1';
  const audit = async (cell, sheetId = auditId) => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'formulaAudit', sheet: sheetId, cell, direction: 'precedents',
  })).content;
  await toggleMax(false);
  await openOffice(formulaAuditFixture,grid);
  assert.deepEqual((await audit('B7')).targets.map(target => target.name), ['Q1 data','Q2 data','Q3 data']);
  assert.deepEqual((await audit('B10')).targets.map(target => [target.start, target.end]), [['C5','C5']]);
  assert.deepEqual((await audit('B17')).syntax.expression.arguments.map(value => value.kind), ['boolean','missing','text']);
  await edit();
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'editable reference audit workbook');
  await formulas();
  const mixed = 'IFERROR(INDEX({TRUE,"cargo";#N/A,-1.25E+1},2,1),"blocked")';
  await select('B25');
  await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "B25"'), 'select the literal array sample cell');
  await pressEnter('.worksheet-formula-editing > .worksheet-formula-input', '=' + mixed);
  await until(async () => (await audit('B25')).formula === mixed, 'commit the literal array source to the native AST');
  const recalculate = ribbon + ' button[aria-label="计算工作簿"]:not(:disabled)';
  await until(() => evaluate('Boolean(' + ui(recalculate) + ')'), 'the workbook recalculation button is ready');
  const trace = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(),view:'xlsx-agent-ast',selector:{scope:'calculation',sheetId:auditId,cell:'B25'},
  })).content.xlsx;
  const beforeCalculation = await trace();
  const beforeRevision = await revision();
  await mouseClick(recalculate);
  // A complete pass that confirms all cached values should not add a history step.
  await until(async () => (await trace()).evaluationEpoch > beforeCalculation.evaluationEpoch,
    'the engine published a new calculation report');
  const afterCalculation = await trace();
  assert.equal(afterCalculation.generation,beforeCalculation.generation);
  assert.equal(await revision(),beforeRevision);
  assert.notEqual(afterCalculation.execution,'unverified');
  console.log('Recalculated B25',afterCalculation.execution,beforeCalculation.evaluationEpoch,afterCalculation.evaluationEpoch);
  const rendered = async (sheetName, ref, expected) => {
    const tab = sel('.worksheet-tab', sheetName);
    if (await evaluate(ui(tab) + '?.getAttribute("aria-selected") !== "true"')) {
      await hit('show worksheet ' + sheetName, tab);
      await until(() => evaluate(ui(tab) + '?.getAttribute("aria-selected") === "true"'), 'paint worksheet ' + sheetName);
    }
    await select(ref);
    const active = ui(grid + ' td.worksheet-active-cell[data-cell=' + JSON.stringify(ref) + ']');
    await until(() => evaluate('Boolean(' + active + ')'), 'bring ' + ref + ' into the grid window');
    let observed;
    try {
      await until(async () => {
        observed = await evaluate(active + '?.textContent.trim()');
        return observed === expected;
      }, sheetName + '!' + ref + ' displays the calculated text ' + expected);
    } catch (error) {
      await shot('xlsx-10-reference-audit-value-mismatch');
      throw new Error(error.message + ', observed ' + JSON.stringify(observed), { cause: error });
    }
  };
  for (const [ref, expected] of [['B5','20'],['B7','91'],['B9','10'],['B10','5'],['B14','52'],['B18','4'],['B23','25'],['B25','blocked']]) {
    await rendered(auditName,ref,expected);
  }
  await rendered('Q3 data','F5','58');
  await rendered('Q3 data','H4','14');
  await rendered('Q3 data','J5','87');
  await rendered('Q3 data','M5','93');
  await saveDocument();
  const savedAudit = open(auditPath,readFileSync(auditPath));
  const [auditSheet,,, groupSheet] = [...savedAudit.ast().worksheets.values()];
  const sourceOf = (sheet, ref) => sheet.cells.find(cell => cell.reference === ref)?.formula;
  assert.equal(sourceOf(auditSheet,'B25').text,mixed);
  assert.equal(sourceOf(groupSheet,'F5').masterCell,'F4');
  assert.equal(sourceOf(groupSheet,'H4').range.reference,'H4:H5');
  assert.equal(sourceOf(groupSheet,'J4').inputCell1,'B4');
  assert.equal(sourceOf(groupSheet,'L4').inputCell2,'C4');
  savedAudit.close();
  await reopenSavedOffice(formulaAuditFixture,grid);
  await rendered(auditName,'B7','91');
  await rendered(auditName,'B25','blocked');
  await shot('xlsx-10-reference-audit-and-literal-arrays-reopened');
  if(savedChecklistSamples) copyFileSync(auditPath,join(savedChecklistSamples,'xlsx-10-reference-audit-reopened.xlsx'));
  passed(...Array.from({length:24},(_,index) => 'XLSX-P' + (175 + index)));
}
