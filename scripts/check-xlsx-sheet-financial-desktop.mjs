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
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const workbook='xlsx-108-harbor-budget-comparison.xlsx';
const sheet='Harbor Budget';
const grid='.worksheet-grid';
const primary='.document-body '+grid;
const opposite='.worksheet-companion '+grid;
const ribbon='.document-ribbon:not([hidden])';
const dialog='.sheet-formula-freeze[role=dialog]';
const input='.worksheet-formula-editing > .worksheet-formula-input';
const address='.worksheet-formula-editing > input:first-child';
export const xlsxSheetFinancialFixtures=[workbook];

export async function checkXlsxSheetFinancial(context) {
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,
    saveDocument,project,savedChecklistSamples,passed,resize,toggleMax,pressEnter}=context;
  const path=join(project,workbook);
  const original=unzipSync(readFileSync(path));
  const cell=(side,ref)=>side+' td[data-cell='+JSON.stringify(ref)+']';
  const marked=(side,ref,expected)=>until(()=>evaluate(ui(cell(side,ref))+'?.dataset.sheetDifference === '+JSON.stringify(expected)),
    'paint '+ref+' as '+expected+' in '+side);
  const edit=()=>hit('show worksheet editing tools','.document-mode[aria-label="编辑"]');
  const openComparison=async()=>{
    await hit('show workbook view controls','button[aria-label="工作簿视图"]');
    await hit('enable side-by-side sheet comparison','[role=menuitem][aria-label="并排比较工作表"]');
    await until(()=>evaluate('Boolean('+ui('.office-center[data-sheet-companion="compare"] .worksheet-companion')+')'),'the workbook has two genuine grid panes');
  };
  const closeComparison=()=>hit('close the comparison worksheet view','.worksheet-companion-close');
  async function comparison() {
    for(const side of [primary,opposite]) {
      await marked(side,'B4','different');
      await marked(side,'B6','different');
      assert.equal(await evaluate(ui(cell(side,'B5'))+'.hasAttribute("data-sheet-difference")'),false);
    }
    await marked(primary,'A7','only-here');
    await marked(primary,'A8','only-other');
    await marked(opposite,'A7','only-other');
    await marked(opposite,'A8','only-here');
    const marker=await evaluate('getComputedStyle('+ui(cell(primary,'B4'))+', "::after").borderTopStyle');
    assert.equal(marker,'solid');
  }
  async function select(ref) {
    await until(()=>evaluate('Boolean('+ui(input+':not([readonly]):not(:disabled)')+')'),'enable the formula entry');
    await pressEnter(address,ref);
    await until(()=>evaluate(ui(primary+' td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(ref.split(':')[0])),'select '+ref);
  }
  async function readFormula(ref, value) {
    await select(ref);
    await until(()=>evaluate(ui(input)+'?.value === '+JSON.stringify(value)),ref+' formula bar '+value);
  }
  async function enter(ref,text,display) {
    await select(ref);
    await pressEnter(input,text);
    await gridValue(sheet,ref,display);
  }

  await resize(1680,1000);
  await openOffice(workbook,grid);
  await gridValue(sheet,'A1','HARBOR BUDGET CONTROL');
  await openComparison();
  await comparison();
  await shot('checklist-xlsx-108-side-by-side-cell-differences');
  const command=async label=>{
    await hit('open comparison settings','button[aria-label="工作簿视图"]');
    await hit(label,'[role=menuitem][aria-label="'+label+'"]');
  };
  const scroll=(side,y)=>evaluate(ui(side+' .worksheet-scroll')+'.scrollTop='+y);
  const at=(side,y)=>until(()=>evaluate(ui(side+' .worksheet-scroll')+'.scrollTop==='+y),side+' synchronized scroll '+y);
  await command('同步滚动');
  await scroll(primary,180);
  await at(opposite,180);
  await scroll(opposite,60);
  await at(primary,60);
  await command('同步滚动');
  await scroll(primary,0);
  await command('重置窗口位置');
  await at(opposite,0);
  passed('XLSX-L-127');
  await closeComparison();
  await until(()=>evaluate('!'+ui('[data-sheet-difference]')),'closing comparison removes marks from the main sheet');
  await edit();
  await readFormula('F4','=B4*B5+0.125');
  await select('F4:F6');
  await hit('show native formula tools',ribbon+' [role=tab][aria-label="公式"]');
  await hit('preview freezing the current formula result',ribbon+' button[aria-label="转换公式为固定数值"]');
  await until(()=>evaluate(ui(dialog+' [role=status]')+'?.textContent.includes("F4:F6 · 2 个公式可转换 · 1 个保留")'),
    'the user sees the exact convertible count and a retained error');
  await until(()=>evaluate(ui(dialog+' [data-frozen-formula="F4"]')+'?.textContent.includes("1893.625")'),
    'the user sees full underlying precision before confirmation');
  await shot('checklist-xlsx-108-formula-freeze-confirmation');
  await hit('confirm only the displayed formula values',dialog+' button[aria-label="确认替换公式"]:not(:disabled)');
  await until(()=>evaluate('!'+ui(dialog)),'the confirmed native formula conversion commits');
  await readFormula('F4','1893.625');
  await readFormula('F5','555');
  await readFormula('F6','=1/0');
  await readFormula('F7','=F4*2');
  await enter('E4','USD 1,234.567','USD 1,234.57');
  await enter('E5','(€ 1.234,56)','(€ 1,234.56)');
  await enter('E6','€ 10,00','€ 10,00');
  await enter('E7','USD 120.75','USD 120.75');
  await enter('E8',"'USD 1,234.567",'USD 1,234.567');
  await readFormula('E4','1234.567');
  await shot('checklist-xlsx-108-currency-display-and-precision');
  await saveDocument();
  const saved=unzipSync(readFileSync(path));
  for(const part of ['xl/styles.xml','xl/worksheets/sheet2.xml']) assert.deepEqual(saved[part],original[part],part);
  const xml=Buffer.from(saved['xl/worksheets/sheet1.xml']).toString();
  assert.match(xml,/<c r="E4"[^>]*><v>1234\.567<\/v><\/c>/u);
  assert.match(xml,/<c r="E5"[^>]*><v>-1234\.56<\/v><\/c>/u);
  assert.match(xml,/<c r="F4"[^>]*><v>1893\.625<\/v><\/c>/u);
  assert.match(xml,/<c r="F5"[^>]*><v>555<\/v><\/c>/u);
  assert.match(xml,/<c r="F6"[^>]*><f>1\/0<\/f><v>#DIV\/0!<\/v><\/c>/u);
  assert.match(xml,/<c r="F7"[^>]*><f>F4\*2<\/f><v>3787\.25<\/v><\/c>/u);

  await reopenSavedOffice(workbook,grid);
  await gridValue(sheet,'E4','USD 1,234.57');
  await gridValue(sheet,'E5','(€ 1,234.56)');
  await gridValue(sheet,'F7','3787.25');
  await openComparison();
  await comparison();
  await marked(primary,'E4','only-here');
  await marked(opposite,'E4','only-other');
  await shot('checklist-xlsx-108-native-budget-saved-reopened');
  await closeComparison();
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-108-desktop-budget-reopened.xlsx'));
  }
  await toggleMax(false);
  passed('XLSX-E275','XLSX-E276','XLSX-E277');
}
