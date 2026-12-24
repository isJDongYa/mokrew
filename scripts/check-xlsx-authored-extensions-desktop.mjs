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

const filename = 'xlsx-67-soundings-extension-register.xlsx';
const dialog = '.workbook-package-dialog[open]';
const records = dialog + ' .workbook-package-records';
const row = kind => records + ' [data-workbook-extension="' + kind + '"]';
const grid = '.worksheet-grid';
export const xlsxAuthoredExtensionFixtures = [filename];

export async function checkXlsxAuthoredExtensions(context) {
  const { resize,openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const file = join(project,filename);
  const original = unzipSync(readFileSync(file));
  const displays = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const edit = () => hit('show native worksheet editing tools','.document-mode[aria-label="编辑"]');
  const close = () => hit('close workbook extensions panel',dialog+' button[aria-label="关闭"]');
  async function inspect() {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('inspect workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show stored workbook extension details',dialog+' [data-workbook-package-section="extensions"]');
  }
  async function filter(query) {
    await valueOf(dialog+' input[type=search]',query);
    await hit('filter authored extension records',dialog+' button[aria-label="查找"]');
  }

  // Chart rendering is deferred while its anchor is outside the visible sheet.
  await resize(1480,960);
  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','SOUNDINGS EXTENSION REGISTER');
  await gridValue('Intake Ledger','C3','14');
  await gridValue('Intake Ledger','D3','19');
  await gridValue('Field Notes','A1','INTAKE FIELD NOTES');
  await until(()=>evaluate('Boolean('+ui('.worksheet-drawings .office-chart')+')'),'draw the chart whose authored accessibility metadata is inspected');
  await shot('checklist-xlsx-67-actual-chart');
  await gridValue('Intake Ledger','D9','94');
  await edit();
  await inspect();
  await filter('_xlfn.');
  for (const name of ['_xlfn.IFNA','_xlfn.XLOOKUP','_xlfn._xlws.FILTER']) await displays(records,name);
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(row('function'))+').length'),3);
  assert.doesNotMatch(await evaluate(ui(records)+'.textContent'),/_xlfn.FAKE/u);
  await shot('checklist-xlsx-67-function-names');
  await filter('');
  for (const term of ['Harbor Archive Registry','https://archive.example/tidal-observations','Restricted to licensed survey reporting'])
    await displays(row('provenance'),term);
  await displays(row('person'),'Harbor Field Reviewer');
  await displays(row('thread'),'Cross-check this sounding against the etched datum.');
  for (const term of ['Soundings intake form','Identify your station · Station','Record north water level · North gate'])
    await displays(row('survey'),term);
  await shot('checklist-xlsx-67-linked-form-and-source');
  for (const term of ['Graph of readings from the north station','Archived north gauge chart'])
    await displays(row('chart-access'),term);
  for (const term of ['Daily sounding stations and the archived north gauge','Two columns identify each station and its north gauge value'])
    await displays(row('table-access'),term);
  await shot('checklist-xlsx-67-accessible-chart-and-table');
  await close();

  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'ensure formula text input can edit a native cell');
  await pressEnter('.worksheet-formula > input:first-child','B5');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select cell B5');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue('Intake Ledger','D9','104');
  await saveDocument();
  const updated = unzipSync(readFileSync(file));
  for (const part of ['xl/richData/source-values.xml','xl/richData/source-flags.xml','xl/surveys/soundings-intake.xml','xl/persons/collaborators.xml',
    'xl/threadedComments/author-observations.xml','xl/tables/soundings.xml','xl/drawings/drawing1.xml']) assert.deepEqual(updated[part],original[part],part);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','B5','24');
  await gridValue('Intake Ledger','D9','104');
  await edit();
  await inspect();
  await displays(row('provenance'),'Restricted to licensed survey reporting');
  await displays(row('survey'),'Soundings intake form');
  await displays(row('chart-access'),'Archived north gauge chart');
  await displays(row('table-access'),'Daily sounding stations and the archived north gauge');
  await shot('checklist-xlsx-67-extensions-after-disk-reopen');
  await close();
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'xlsx-67-desktop-authored-extensions-reopened.xlsx'));
  }
  passed('XLSX-P275','XLSX-P276','XLSX-P277','XLSX-P278');
}
