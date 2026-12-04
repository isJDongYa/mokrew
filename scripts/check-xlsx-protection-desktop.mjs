import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
const filename='xlsx-53-intake-control-register.xlsm';
const priorFile='xlsx-39-transitional-calibration-schema.xlsx';
const overview='.workbook-package-dialog[open]';
const records=overview+' .workbook-package-records';
const formula='.worksheet-formula > input:last-child';
const sheetAddress='.worksheet-formula > input:first-child';
const paper='.worksheet-grid';
export const xlsxProtectionFixtures=[filename,priorFile];

export async function checkXlsxProtection(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,click,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue,waitForForm }=context;
  const original=unzipSync(readFileSync(join(project,filename)));
  const contains=(selector,value)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'display '+value);
  const button=caption=>'.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
  const review=()=>hit('open workbook Review ribbon','[role=tab][aria-label="审阅"]');
  const edit=async()=>{
    await hit('enable workbook editing','.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui('.document-ribbon:not([hidden]) .office-file-menu')+')'),'workbook edit ribbon loaded');
  };
  const command=caption=>hit(caption,button(caption)+':not(:disabled)');
  const permission=(caption,disabled)=>until(()=>evaluate(ui(button(caption))+'?.disabled === '+disabled),caption+' '+(disabled?'disabled':'enabled'));
  async function locate(active) {
    await pressEnter(sheetAddress,active);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(active)),'selected '+active);
  }
  async function inspect() {
    await hit('open workbook file actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open Workbook package inspector','[role=menuitem][aria-label="检查工作簿封装"]');
    await contains(overview+' .workbook-package-identity','XLS');
  }
  const close=()=>hit('close package inspector',overview+' button[aria-label="关闭"]');
  const isReadOnly=value=>until(()=>evaluate(ui(formula)+'?.readOnly === '+value),value?'locked cell entry disabled':'allowed range can be edited');

  await openOffice(filename,paper);
  await gridValue('Intake Ledger','A1','CANAL INTAKE INSPECTION');
  await edit();
  await inspect();
  await hit('open passive macro and legacy control catalog',overview+' [data-workbook-package-section="resources"]');
  for (const value of ['VBA 宏项目','旧式 ActiveX 控件','xl/vbaProject.bin','xl/activeX/activeX1.xml','执行已禁用']) await contains(records,value);
  await shot('checklist-xlsx-53-passive-resources');
  await close();
  await review();
  await command('允许编辑区域');
  const form='.form-popover';
  await until(()=>evaluate('Boolean('+ui(form+' input[aria-label="名称"]')+')'),'show allowed range title and cell coordinates');
  await valueOf(form+' input[aria-label="名称"]','Gauge recording range');
  await valueOf(form+' input[aria-label="单元格范围"]','B5:B6 C7');
  await click(form+' button[type=submit]');
  await waitForForm();
  await command('保护工作表');
  await review();
  await permission('允许编辑区域',true);
  await permission('取消工作表保护',false);
  await command('保护工作簿结构');
  await review();
  await permission('取消工作簿结构保护',false);
  await shot('checklist-xlsx-53-review-allowed-actions');
  await hit('view locked sheet management operations','[role=tab][aria-label="开始"]');
  await permission('新建工作表',true);
  await permission('重命名工作表',true);
  await until(()=>evaluate('!'+ui('button.worksheet-new-tab')),'tab strip also disables structural changes');
  await locate('A1');
  await isReadOnly(true);
  await gridValue('Intake Ledger','A1','CANAL INTAKE INSPECTION');
  await shot('checklist-xlsx-53-locked-cell');
  await locate('B5');
  await isReadOnly(false);
  await pressEnter(formula,'33');
  await gridValue('Intake Ledger','D9','113');
  await locate('C7');
  await isReadOnly(false);
  await pressEnter(formula,'17');
  await gridValue('Intake Ledger','D9','115');
  await saveDocument();
  const saved=unzipSync(readFileSync(join(project,filename)));
  for (const path of ['xl/vbaProject.bin','xl/activeX/activeX1.xml','xl/activeX/activeX1.bin']) assert.deepEqual(saved[path],original[path]);
  await reopenSavedOffice(filename,paper);
  await gridValue('Intake Ledger','B5','33');
  await gridValue('Intake Ledger','C7','17');
  await gridValue('Intake Ledger','D9','115');
  await edit();
  await locate('A1');
  await isReadOnly(true);
  await locate('B5');
  await isReadOnly(false);
  await shot('checklist-xlsx-53-protected-workbook-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,filename),join(savedChecklistSamples,'xlsx-53-desktop-protected-reopened.xlsm'));
  }
  await toggleMax(false);

  await openOffice(priorFile,paper);
  await gridValue('Calibration','A1','TRANSITIONAL CALIBRATION');
  await edit();
  await review();
  await permission('取消工作簿结构保护',true);
  await permission('取消工作表保护',true);
  await shot('checklist-xlsx-53-authored-password-lock');
  await toggleMax(false);
  passed('XLSX-E289','XLSX-E290','XLSX-E291','XLSX-E292','XLSX-E294');
}
