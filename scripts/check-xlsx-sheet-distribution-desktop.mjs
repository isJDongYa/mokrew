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
import { copyFileSync,existsSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const workbook='xlsx-101-harbor-linked-intake.xlsx';
const responses='xlsx-101-authorized-form-responses.xlsx';
const exported='Field Notes-B3-C5.xlsx';
const grid='.worksheet-grid';
const survey='.worksheet-survey-intake[open]';
const share='.worksheet-share-range[open]';
const inspect='.workbook-package-dialog[open]';
const picker='.path-picker[open]';
const query=inspect+' [data-workbook-data-source="query"]';
export const xlsxSheetDistributionFixtures=[workbook,responses];

export async function checkXlsxSheetDistribution(context) {
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,valueOf,evaluate,shot,
    saveDocument,project,savedChecklistSamples,call,passed,resize,toggleMax}=context;
  const workbookPath=join(project,workbook);
  const sourcePath=join(project,responses);
  const exportPath=join(project,exported);
  const initial=unzipSync(readFileSync(workbookPath));
  const display=(selector,value)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const close=dialog=>hit('close workbook dialog',dialog+' button[aria-label="关闭"]');
  const edit=()=>hit('show worksheet editing tools','.document-mode[aria-label="编辑"]');

  async function checkRecords() {
    await gridValue('Intake Ledger','A9','South gate');
    await gridValue('Intake Ledger','B9','12.75');
    await gridValue('Intake Ledger','A10','North canal');
    await gridValue('Intake Ledger','B10','17.25');
  }
  async function checkQueryRefresh() {
    await hit('open File ribbon actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('inspect workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show saved query preferences',inspect+' [data-workbook-package-section="data-sources"]');
    await valueOf(inspect+' input[type=search]','SurveyImport');
    await hit('find bound table query',inspect+' button[aria-label="查找"]');
    await display(query,'A4:B10');
    await until(()=>evaluate(`(() => {
      const list = ${ui(query)};
      if (!list) return false;
      const fields = new Map(Array.from(list.querySelectorAll('dt')).map(item => [item.textContent, item.nextElementSibling?.textContent]));
      return fields.get('打开时刷新') === '否' && fields.get('后台刷新') === '否' && fields.get('源刷新禁用') === '是';
    })()`),'the source query keeps all three authored refresh flags');
  }

  await resize(1536,960);
  await openOffice(workbook,grid);
  await gridValue('Intake Ledger','A1','HARBOR LINKED FORM INTAKE');
  await edit();
  await hit('show Data commands','[role=tab][aria-label="数据"]');
  await hit('inspect worksheet form intake','button[aria-label="查看表单来料"]');
  await display(survey+' [role=status]','Soundings intake form · Intake Ledger!A4:B8 · SoundingsReadings');
  await display(survey+' .worksheet-survey-bindings','Identify your station → Station');
  await display(survey+' .worksheet-survey-bindings','Record north water level → North gate');
  await hit('request an explicitly authorized Forms workbook',survey+' button[aria-label="选择授权的回复工作簿"]:not(:disabled)');
  const address=picker+' .path-picker-toolbar input';
  await until(()=>evaluate('Boolean('+ui(address)+')'),'open Forms workbook file chooser');
  await evaluate(`(() => { const address = ${ui(address)}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
  const ready=picker+' .path-picker-list[aria-busy="false"]';
  await hit('select the local Forms response export',ready+' .path-picker-row[data-path='+JSON.stringify(sourcePath)+']');
  await hit('authorize reading the selected Forms workbook',picker+' .path-picker-accept:not(:disabled)');
  await until(async()=>{
    const error=await evaluate(ui(picker+' .path-picker-error:not([hidden])')+'?.textContent');
    assert.ok(!error,'Forms workbook picker · '+error);
    return evaluate('!'+ui(picker));
  },'finish authorized Forms workbook picker');
  await display(survey+' [role=status]',responses+' · Intake Ledger!A4:B8 · 3 条完整 · 1 条待补充');
  const row=id=>survey+' tr[data-form-response='+JSON.stringify(id)+']';
  await display(row('103'),'缺少必填项 · Record north water level');
  await until(()=>evaluate('Boolean('+ui(row('103')+' input:disabled')+')'),'missing required answers cannot be selected');
  await hit('select completed response 102',row('102')+' input');
  await hit('select completed response 104',row('104')+' input');
  assert.equal(await evaluate(ui(row('101')+' input')+'.checked'),false);
  await shot('checklist-xlsx-101-linked-form-intake');
  await hit('append only selected records to the native table',survey+' button[aria-label="导入选中记录"]:not(:disabled)');
  await until(async()=>{
    if(!await evaluate('Boolean('+ui(survey)+')'))return true;
    const status=await evaluate(ui(survey+' [role=status]')+'?.textContent');
    assert.ok(status?.includes('条完整'),status);
    return false;
  },'the selected form records finish importing');
  await checkRecords();
  await shot('checklist-xlsx-101-selected-native-records');
  await checkQueryRefresh();
  await shot('checklist-xlsx-101-authored-refresh-preferences');
  await close(inspect);
  await saveDocument();
  const saved=unzipSync(readFileSync(workbookPath));
  for(const part of ['xl/surveys/soundings-intake.xml','xl/station-connections.xml','xl/cached-query.xml','xl/worksheets/sheet2.xml'])
    assert.deepEqual(saved[part],initial[part],part);
  assert.match(Buffer.from(saved['xl/tables/soundings.xml']).toString(),/ref="A4:B10"/u);

  await reopenSavedOffice(workbook,grid);
  await checkRecords();
  await edit();
  await checkQueryRefresh();
  await close(inspect);
  await hit('show Review commands','[role=tab][aria-label="审阅"]');
  await hit('open the worksheet range-sharing control','button[aria-label="分享单元格范围"]');
  await valueOf(share+' select[aria-label="共享工作表"]','workbook:sheet:2');
  await valueOf(share+' input[aria-label="共享范围"]','B3:C5');
  await hit('inspect permissions for exactly the selected range',share+' button[aria-label="查看范围权限"]');
  await display(share+' [role=status]','Field Notes!B3:C5 · 3 × 2');
  await display(share+' .worksheet-share-permission[data-permission-name="Survey supervisors"]','B4:C4');
  assert.equal(await evaluate('Boolean('+ui(share+' .worksheet-share-permission[data-permission-name="Registry owner"]')+')'),false);
  await display(share,'当前工作表已启用保护');
  await shot('checklist-xlsx-101-range-permissions');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  try {
    await hit('save a self-contained workbook containing only the selected range',share+' button[aria-label="保存独立工作簿"]:not(:disabled)');
    await display(share+' [role=status]','已生成独立工作簿 · '+exported);
    await until(()=>existsSync(exportPath),'download the native standalone XLSX',30000);
    const standalone=unzipSync(readFileSync(exportPath));
    const xml=Buffer.from(standalone['xl/worksheets/sheet1.xml']).toString();
    assert.match(xml,/<c r="A1"[^>]+s="\d+"/u);
    assert.match(xml,/North gate calibration complete/u);
    assert.doesNotMatch(xml,/Registry owner|South gate sensor stable.*No permission contract/u);
    assert.ok(!Object.keys(standalone).some(item=>item.includes('survey')||item.includes('connection')));
    await shot('checklist-xlsx-101-standalone-workbook-export');
  } finally {await call('Page.setDownloadBehavior',{behavior:'default'})}
  await close(share);
  await toggleMax(false);
  const files=ui('.file-list');
  await until(()=>evaluate('Boolean('+files+')'),'return to project files');
  await evaluate(`${files}.dispatchEvent(new KeyboardEvent('keydown',{key:'ContextMenu',bubbles:true}))`);
  await hit('refresh the file tree after the completed download','[role=menuitem][aria-label="刷新"]');
  await openOffice(exported,grid);
  await gridValue('Field Notes','A1','Observation');
  await gridValue('Field Notes','A2','North gate calibration complete');
  await gridValue('Field Notes','A3','South gate sensor stable');
  await gridValue('Field Notes','B3','Reviewed');
  await shot('checklist-xlsx-101-standalone-range-reopened');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(workbookPath,join(savedChecklistSamples,'xlsx-101-desktop-intake-reopened.xlsx'));
    copyFileSync(exportPath,join(savedChecklistSamples,'xlsx-101-desktop-shared-range.xlsx'));
  }
  await toggleMax(false);
  passed('XLSX-E269','XLSX-E270','XLSX-E271','XLSX-E272','XLSX-E273','XLSX-E278');
}
