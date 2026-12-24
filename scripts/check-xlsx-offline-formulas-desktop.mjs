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

const filename='xlsx-94-offline-formulas.xlsx';
const grid='.worksheet-grid';
const sheet='Intake Ledger';
const originalSource='xl/externalLinks/upstream.xml';
const formulaCells=[['F2','27.625','[1]North Station'],['F3','Gauge snapshot 18:05 UTC','WEBSERVICE'],['F4','11.75','RTD'],['F5','424.32','STOCKHISTORY']];
export const xlsxOfflineFormulaFixtures=[filename];

export async function checkXlsxOfflineFormulas(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,toggleMax,project,pressEnter,
    savedChecklistSamples,ui,passed,gridValue,resize}=context;
  const path=join(project,filename);
  const original=unzipSync(readFileSync(path));
  const ribbon='.document-ribbon:not([hidden])';
  const edit=()=>hit('show worksheet editing tools','.document-mode[aria-label="编辑"]');
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const caption=(reference,state,source)=>until(()=>evaluate(
    ui(cell(reference)+' [data-formula-cache-state='+JSON.stringify(state)+']')+'?.title.includes('+JSON.stringify(source)+')'),
  'show offline state for '+reference+' '+source);
  async function check(result) {
    for(const [ref,value,source] of formulaCells) {
      await gridValue(sheet,ref,value);
      await caption(ref,'cached',source);
    }
    await caption('F6','pending','暂无缓存');
    await gridValue(sheet,'F6','');
    await gridValue(sheet,'F7','7');
    await gridValue(sheet,'F8',String(result));
    for(const ref of ['F7','F8']) assert.equal(await evaluate('Boolean('+ui(cell(ref)+' [data-formula-cache-state]')+')'),false);
  }
  async function select(address) {
    await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'enable the formula entry');
    await pressEnter('.worksheet-formula > input:first-child',address);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(address)),'select '+address);
  }

  await resize(1536,960);
  await openOffice(filename,grid);
  await gridValue(sheet,'A1','HARBOR OFFLINE FORMULAS');
  await check(26);
  await shot('checklist-xlsx-94-offline-values-read');
  await edit();
  await select('F3');
  await hit('show formula auditing tools',ribbon+' [role=tab][aria-label="公式"]');
  await hit('inspect the unresolved cached external precedents',ribbon+' button[aria-label="追踪引用单元格"]');
  await until(()=>evaluate(ui('[role=menu]')+'?.textContent.includes("外部依赖未载入 · 使用已保存值 · WEBSERVICE")'),'show accessible cached formula audit');
  await shot('checklist-xlsx-94-native-formula-audit');
  await evaluate('document.activeElement.dispatchEvent(new KeyboardEvent("keydown",{key:"Escape",bubbles:true}))');
  await select('B5');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue(sheet,'F8','36');
  await hit('recalculate while the sources remain unavailable',ribbon+' button[aria-label="计算工作簿"]');
  await check(36);
  await saveDocument();
  const saved=unzipSync(readFileSync(path));
  assert.deepEqual(saved[originalSource],original[originalSource]);

  await reopenSavedOffice(filename,grid);
  await gridValue(sheet,'B5','24');
  await check(36);
  await shot('checklist-xlsx-94-reopened-cached-formulas');
  await toggleMax(false);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-94-desktop-reopened.xlsx'));
  }
  passed('XLSX-P211','XLSX-V399');
}
