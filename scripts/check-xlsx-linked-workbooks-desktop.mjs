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
import { copyFileSync,mkdirSync,readFileSync,rmSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const filename='xlsx-87-harbor-linked-workbooks.xlsx';
const upstream='xlsx-87-authorized-metrology.xlsx';
const originalTarget='file:///fixture/absent/North%20Station%20Readings.xlsx';
const dialog='.workbook-package-dialog[open]';
const picker='.path-picker[open]';
const grid='.worksheet-grid';
const records=dialog+' .workbook-package-records';
const card=kind=>records+' [data-workbook-data-source='+JSON.stringify(kind)+']';
export const xlsxLinkedWorkbookFixtures=[filename,upstream];

export async function checkXlsxLinkedWorkbooks(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,
    savedChecklistSamples,ui,passed,gridValue}=context;
  const path=join(project,filename);
  const source=join(project,upstream);
  const relationshipTarget=pathToFileURL(source).href;
  const initial=unzipSync(readFileSync(path));
  const edit=()=>hit('show worksheet editing tools','.document-mode[aria-label="编辑"]');
  const close=()=>hit('close workbook package inspection',dialog+' button[aria-label="关闭"]');
  const display=(selector,value)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const anyRecord=value=>display(records,value);

  async function sources() {
    await hit('open File ribbon actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('inspect workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show external workbooks and saved query ranges',dialog+' [data-workbook-package-section="data-sources"]');
  }
  async function query(value) {
    await valueOf(dialog+' input[type=search]',value);
    await hit('filter current workbook sources',dialog+' button[aria-label="查找"]');
  }
  async function choose(label) {
    await hit(label,card('external-book')+' button[aria-label='+JSON.stringify(label)+']');
    const address=picker+' .path-picker-toolbar input';
    await until(()=>evaluate('Boolean('+ui(address)+')'),'open authorized workbook picker');
    await evaluate(`(() => { const address = ${ui(address)}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    const ready = picker+' .path-picker-list[aria-busy="false"]';
    await hit('choose controlled local workbook after navigation',ready+' .path-picker-row[data-path='+JSON.stringify(source)+']');
    await hit('authorize selected workbook',picker+' .path-picker-accept:not(:disabled)');
    await until(async()=>{
      const error = await evaluate(ui(picker+' .path-picker-error:not([hidden])')+'?.textContent');
      assert.ok(!error,label+' · '+error);
      return evaluate('!'+ui(picker));
    },'finish authorized source file operation');
  }
  async function checkCurrent(cache) {
    await query(upstream);
    await display(card('external-book')+'[data-cache-state="saved"]',relationshipTarget);
    await display(card('external-book'),'已保存缓存');
    await anyRecord(cache);
    await anyRecord('2026 Historical archive');
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR LINKED WORKBOOKS');
  await gridValue('Intake Ledger','B5','14');
  await edit();
  await sources();
  await query('North Station Readings.xlsx');
  await display(card('external-book')+'[data-cache-state="saved"]',originalTarget);
  await anyRecord('27.625');
  await shot('checklist-xlsx-87-original-target-cached');
  await query('Forecast Feed.xlsx');
  await display(card('external-book')+'[data-cache-state="unavailable"]','依赖待载入');
  await query('North Station Readings.xlsx');
  await display(card('external-book'),originalTarget);
  await choose('更换外链文件');
  await checkCurrent('27.625');
  await shot('checklist-xlsx-87-relinked-source-retained-cache');
  await choose('授权刷新本地源');
  await checkCurrent('31.875');
  for (const value of ['Rebuilt pressure gate','#DIV/0!','2026 Historical archive']) await anyRecord(value);
  await shot('checklist-xlsx-87-authorized-native-cache-refresh');

  await query('SurveyImport');
  await display(card('query'),'A4:B8');
  const range=card('query')+' input[aria-label="查询表范围"]';
  await valueOf(range,'A4:B7');
  await hit('change the native query output table range',card('query')+' button[aria-label="更新查询表范围"]');
  await display(card('query'),'A4:B7');
  await display(card('query'),'Station · 1');
  await shot('checklist-xlsx-87-native-query-range');
  await close();
  await saveDocument();
  const after=unzipSync(readFileSync(path));
  const delta=Object.keys(initial).filter(name=>!Buffer.from(initial[name]).equals(after[name])).sort();
  assert.deepEqual(delta,['xl/externalLinks/_rels/upstream.xml.rels','xl/externalLinks/upstream.xml','xl/tables/soundings.xml']);
  rmSync(source);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','B5','14');
  await edit();
  await sources();
  await checkCurrent('31.875');
  await anyRecord('2026 Historical archive');
  await shot('checklist-xlsx-87-offline-cache-reopened');
  await query('SurveyImport');
  await display(card('query'),'A4:B7');
  await close();
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-87-desktop-refreshed-reopened.xlsx'));
  }
  passed('XLSX-E226','XLSX-E227','XLSX-E228','XLSX-E229','XLSX-E230');
}
