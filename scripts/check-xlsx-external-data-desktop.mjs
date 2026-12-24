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

const filename = 'xlsx-70-harbor-external-data-cache.xlsx';
const cachedProvider = 'EchoInk.SampleSoundings';
const dialog = '.workbook-package-dialog[open]';
const records = dialog + ' .workbook-package-records';
const row = kind => records + ' [data-workbook-data-source="' + kind + '"]';
const grid = '.worksheet-grid';
export const xlsxExternalDataFixtures = [filename];

export async function checkXlsxExternalData(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const path = join(project,filename);
  const initial = unzipSync(readFileSync(path));
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const edit = () => hit('show the native worksheet editing tools','.document-mode[aria-label="编辑"]');
  const close = () => hit('close external data report',dialog+' button[aria-label="关闭"]');
  async function inspect() {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('inspect workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show external data records',dialog+' [data-workbook-package-section="data-sources"]');
  }
  async function find(query) {
    await valueOf(dialog+' input[type=search]',query);
    await hit('filter external data records',dialog+' button[aria-label="查找"]');
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR EXTERNAL DATA CACHE');
  await gridValue('Intake Ledger','A5','Tide gauge');
  await gridValue('Intake Ledger','B5','14');
  await gridValue('Intake Ledger','D9','94');
  await shot('checklist-xlsx-70-saved-query-grid');
  await edit();
  await inspect();
  await find('SurveyImport');
  for (const term of ['查询表','SurveyImport','A4:B8','Station · 1','North gate · 2','打开时刷新','后台刷新','源刷新禁用'])
    await display(row('query'),term);
  await shot('checklist-xlsx-70-query-definition-refresh-cache-range');
  await find('registry:ssoref:harbor-19');
  for (const term of ['Archived tide survey','数据类型','凭据方法','stored','registry:ssoref:harbor-19','ArchivedTideSurvey.odc'])
    await display(row('connection'),term);
  await shot('checklist-xlsx-70-connection-credential-reference');
  await find('North Station Readings.xlsx');
  for (const term of ['North Station Readings.xlsx','Harbor History','ObservedDepth','file:///fixture/absent/North%20Station%20Readings.xlsx'])
    await display(row('external-book'),term);
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(row('external-cell'))+').length'),5);
  await display(records,'27.625');
  await display(records,'Galvanic gate');
  await shot('checklist-xlsx-70-offline-external-cache');
  await find('ArchivedRange');
  for (const term of ['NorthGauge','ArchivedSurveyProvider']) await display(row('dde'),term);
  await display(records,'21.25');
  await display(records,'Signed at north gate');
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(row('dde-value'))+').length'),4);
  await shot('checklist-xlsx-70-dde-cache');
  await find('Calibration gate preview');
  for (const term of ['ArchiveLedger.Preview','Calibration gate preview','file:///fixture/absent/Calibration%20Gate.ole']) await display(row('ole-link'),term);
  await find(cachedProvider);
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(row('volatile'))+').length === 2'),'show both volatile cache records');
  for (const term of [cachedProvider,'realTimeData','1:A11','North gauge checked at 06:20','1:B5','14'])
    await display(records,term);
  await shot('checklist-xlsx-70-volatile-source');
  await close();

  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'enable native sheet value input');
  await pressEnter('.worksheet-formula > input:first-child','B5');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select a real cell in the source table');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue('Intake Ledger','D9','104');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  for (const part of ['xl/externalLinks/upstream.xml','xl/externalLinks/dde.xml','xl/externalLinks/ole.xml',
    'xl/station-connections.xml','xl/cached-query.xml','xl/volatile-readings.xml']) assert.deepEqual(saved[part],initial[part],part);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','B5','24');
  await gridValue('Intake Ledger','D9','104');
  await edit();
  await inspect();
  await find('27.625');
  await display(row('external-cell'),'North Station');
  await display(row('external-cell'),'27.625');
  await shot('checklist-xlsx-70-external-cache-reopened');
  await close();
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-70-desktop-external-data-reopened.xlsx'));
  }
  passed('XLSX-P209','XLSX-P224','XLSX-P225','XLSX-P226','XLSX-P227','XLSX-P228','XLSX-P229','XLSX-P230','XLSX-P231','XLSX-P232','XLSX-P233','XLSX-V021');
}
