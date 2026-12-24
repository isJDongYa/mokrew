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

const filename='xlsx-99-future-functions.xlsx';
const grid='.worksheet-grid';
const sheet='Function inventory';
const dialog='.workbook-package-dialog[open]';
const records=dialog+' .workbook-package-records';
export const xlsxFutureFunctionFixtures=[filename];

export async function checkXlsxFutureFunctions(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,
    savedChecklistSamples,ui,passed,gridValue,resize}=context;
  const path=join(project,filename);
  const ribbon='.document-ribbon:not([hidden])';
  const edit=()=>hit('show spreadsheet editing tools','.document-mode[aria-label="编辑"]');
  const close=()=>hit('close workbook extension inventory',dialog+' button[aria-label="关闭"]');
  const display=(selector,value)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const report=kind=>records+' [data-workbook-extension="function"][data-function-support='+JSON.stringify(kind)+']';

  async function functions() {
    await hit('open File actions',ribbon+' .office-file-menu');
    await hit('open workbook inspection','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('open the authored extension inventory',dialog+' [data-workbook-package-section="extensions"]');
  }
  async function find(term) {
    await valueOf(dialog+' input[type=search]',term);
    await hit('inspect function '+term,dialog+' button[aria-label="查找"]');
  }
  async function verify(capture) {
    await functions();
    await find('_xlfn._xlws.FILTER');
    for(const term of ['_xlfn._xlws.FILTER','D5','2021','可原生重算']) await display(report('recalculate'),term);
    if(capture) await shot('checklist-xlsx-99-filter-native-recalculation-inventory');
    await find('_xlfn._xlws.PY');
    for(const term of ['_xlfn._xlws.PY','D6','Microsoft 365','保留原公式与缓存']) await display(report('preserve-only'),term);
    if(capture) await shot('checklist-xlsx-99-python-preserve-only-inventory');
    const unpublished = ['ECMA.CEILING', '_xlfn.PQSOURCE', '_xlfn.PYTHON_STR',
      '_xlfn.PYTHON_TYPE', '_xlfn.PYTHON_TYPENAME', '_xlfn.QUERYSTRING'];
    for (const [index, token] of unpublished.entries()) {
      await find(token);
      const scope = report(index === 0 ? 'recalculate' : 'preserve-only');
      await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(scope)})).some(
        entry => entry.querySelector('.workbook-package-key')?.textContent === ${JSON.stringify(token)}
          && entry.textContent.includes('未公开'))`), 'show the unpublished version for ' + token);
      if (capture) await shot('checklist-xlsx-99-unpublished-version-' + (index + 1));
    }
    await find('_xlfn.SWITCH');
    await display(report('recalculate'), '2016 / 2019');
    await close();
  }

  await resize(1536,960);
  const source=readFileSync(path);
  const original=new TextDecoder().decode(unzipSync(source)['xl/worksheets/sheet1.xml']);
  assert.match(original,/<c r="D5"[^>]*><f>SUM\(_xlfn\._xlws\.FILTER.*?<\/f><v>-444<\/v><\/c>/u);
  await openOffice(filename,grid);
  await gridValue(sheet,'A1','MICROSOFT FUTURE FUNCTION REGISTRY');
  await gridValue(sheet,'D5','4');
  await gridValue(sheet,'D6','-444');
  await edit();
  await verify(true);
  const id=await context.activeDocument();
  const trace=async()=> (await context.host.runtime.dispatch('document.preview',{id,view:'xlsx-agent-ast',
    selector:{scope:'calculation',sheetId:'workbook:sheet:1',cell:'D5'}})).content.xlsx;
  const previous=await trace();
  await hit('open the Formula tools',ribbon+' [role=tab][aria-label="公式"]');
  await hit('run native workbook recalculation',ribbon+' button[aria-label="计算工作簿"]');
  await until(async()=>(await trace()).evaluationEpoch>previous.evaluationEpoch,'recalculate D5');
  assert.equal((await trace()).execution,'evaluated');
  assert.equal((await context.host.runtime.dispatch('document.status',{id})).dirty,false);
  assert.deepEqual(readFileSync(path),source);
  await gridValue(sheet,'D5','4');
  await gridValue(sheet,'D6','-444');
  await gridValue(sheet,'D7','1');
  await shot('checklist-xlsx-99-formulas-calculated-in-app');
  await context.pressEnter('.worksheet-formula-editing > input:first-child','J3');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==="J3"'),'select a blank cell');
  await context.pressEnter('.worksheet-formula-editing > .worksheet-formula-input','37');
  await gridValue(sheet,'J3','37');
  await hit('undo marker','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await gridValue(sheet,'J3','');
  await hit('redo marker','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await gridValue(sheet,'J3','37');
  await saveDocument();
  const saved=new TextDecoder().decode(unzipSync(readFileSync(path))['xl/worksheets/sheet1.xml']);
  assert.match(saved,/<c r="D5"[^>]*><f>SUM\(_xlfn\._xlws\.FILTER.*?<\/f><v>4<\/v><\/c>/u);
  assert.match(saved,/<c r="D6"[^>]*><f>_xlfn\._xlws\.PY\(.*?<\/f><v>-444<\/v><\/c>/u);

  await reopenSavedOffice(filename,grid);
  await gridValue(sheet,'J3','37');
  await gridValue(sheet,'D5','4');
  await gridValue(sheet,'D6','-444');
  await gridValue(sheet,'D7','1');
  await shot('checklist-xlsx-99-formulas-reopened');
  await edit();
  await verify(false);
  await toggleMax(false);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-99-desktop-reopened.xlsx'));
  }
  passed('XLSX-V385','XLSX-V386');
}
