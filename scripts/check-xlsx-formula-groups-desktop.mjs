import assert from 'node:assert/strict';
import { copyFileSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { arrayExpression,arrayResults,formulaGroupFixture,sharedExpression,sharedResults,verifyFormulaGroups } from './check-xlsx-formula-groups.mjs';

export const xlsxFormulaGroupFixtures=[formulaGroupFixture];
const grid='.worksheet-grid:not([hidden])';
const ribbon='.document-ribbon:not([hidden])';
const panel='.sheet-formula-group[role=dialog]';
const sheet='Grouped formulas';
const sel=(part,label)=>part+'[aria-label='+JSON.stringify(label)+']';
export async function checkXlsxFormulaGroups({openOffice,reopenSavedOffice,saveDocument,evaluate,until,activeDocument,host,
  tree,project,gridValue,pressEnter,hit,ui,valueOf,resize,shot,passed,savedChecklistSamples}) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path=join(project,formulaGroupFixture);
  const select=(ref)=>pressEnter('.worksheet-formula > input:first-child',ref);
  const edit=()=>hit('open spreadsheet edit mode','.document-mode[aria-label="编辑"]');
  const formulas=()=>hit('select the formulas ribbon',sel(ribbon+' [role=tab]','公式'));
  const value=(ref,expected)=>gridValue(sheet,ref,expected);
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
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

  await group('I4','array');
  assert.equal(await evaluate(ui(sourceFormula)+'.value'),'=TRANSPOSE(A8:B9)');
  await fill(arrayExpression,'H3:I5');
  for(const [ref,data] of Object.entries(arrayResults)) await value(ref,String(data));
  await value('I6','911');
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
}
