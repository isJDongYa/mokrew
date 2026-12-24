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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
const name = family => 'xlsx-39-' + family + '-calibration-schema.xlsx';
const table = '.worksheet-grid';
const schema = '.workbook-schema-dialog[open]';
const info = '.workbook-package-dialog[open]';
const source = '.workbook-compatibility-dialog[open]';
const locked = 'xl/worksheets/locked.xml';
const ledger = 'xl/worksheets/ledger.xml';
export const xlsxSchemaFixtures = ['strict','transitional','invalid'].map(name);

export async function checkXlsxSchema(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'display '+value);
  const edit = () => hit('enable workbook editing ribbon','.document-mode[aria-label="编辑"]');
  const file = () => hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
  const close = dialog => hit('close the workbook inspection pane',dialog+' button[aria-label="关闭"]');
  const openTool = async (label, purpose) => {
    await file();
    await hit(purpose,'[role=menuitem][aria-label='+JSON.stringify(label)+']');
  };
  async function validate(family) {
    await openTool('验证 XML 模式','validate all workbook XML parts');
    await display(schema+' [role=status]',family+' · 已检查 3 个 XML 部件');
    await display(schema+' [role=status]','模式验证通过');
  }

  for (const [family,label] of [['strict','Strict'],['transitional','Transitional']]) {
    const filename=name(family);
    await openOffice(filename,table);
    await gridValue('Calibration','A1',family.toUpperCase()+' CALIBRATION');
    await shot('checklist-xlsx-39-'+family+'-prepared-cells');
    const original=unzipSync(readFileSync(join(project,filename)));
    await edit();
    await openTool('检查工作簿封装','show native workbook, sheet and range protection');
    for (const value of ['工作簿结构','工作簿窗口','工作表保护','Calibration','保护范围','Calibration entries','B4:C4 E6','访问描述符',
      family==='strict'?'现代密码验证':'旧式密码验证']) await display(info+' .workbook-package-records',value);
    await shot('checklist-xlsx-39-'+family+'-protection-scopes');
    await close(info);
    await validate(label);
    await shot('checklist-xlsx-39-'+family+'-schema');
    await close(schema);
    await gridValue('Survey Ledger','B6','23');
    await pressEnter('.worksheet-formula > input:first-child','B5');
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select unlocked B5 on the independent worksheet');
    await pressEnter('.worksheet-formula-input','27');
    await gridValue('Survey Ledger','B6','32');
    await saveDocument();
    const saved=unzipSync(readFileSync(join(project,filename)));
    assert.deepEqual(saved[locked],original[locked]);
    await reopenSavedOffice(filename,table);
    await gridValue('Survey Ledger','B5','27');
    await gridValue('Survey Ledger','B6','32');
    await shot('checklist-xlsx-39-'+family+'-reopened-ledger');
    await edit();
    await validate(label);
    await close(schema);
    await toggleMax(false);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(join(project,filename),join(savedChecklistSamples,filename.replace('39-','39-desktop-reopened-')));
    }
  }

  await openOffice(name('invalid'),table);
  await gridValue('Calibration','A1','INVALID CALIBRATION');
  await edit();
  await openTool('源 XML 和兼容性','select the invalid worksheet source part');
  const parts=source+' .workbook-source-controls select:first-of-type';
  await until(()=>evaluate(ui(parts)+'?.value === "xl/workbook.xml"'),'list the exact workbook package XML parts');
  await valueOf(parts,ledger);
  await hit('validate only the selected worksheet source',source+' button[aria-label="验证所选部件"]');
  await display(schema+' [role=status]','Strict · 已检查 1 个 XML 部件');
  await display(schema+' .word-schema-issues','unlistedFormat');
  await display(schema+' .word-schema-issues',ledger);
  assert.equal(await evaluate(ui(schema+' .word-schema-issues')+'.textContent.includes('+JSON.stringify(locked)+')'),false);
  await shot('checklist-xlsx-39-selected-schema-diagnostic');
  await close(schema);
  await close(source);
  await toggleMax(false);
  passed('XLSX-P028','XLSX-P064','XLSX-V006','XLSX-V007');
}
