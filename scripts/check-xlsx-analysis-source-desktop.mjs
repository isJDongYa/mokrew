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

const filename = 'xlsx-73-harbor-analysis-and-model.xlsx';
const dialog = '.workbook-package-dialog[open]';
const records = dialog + ' .workbook-package-records';
const row = kind => records + ' [data-workbook-data-source="' + kind + '"]';
const grid = '.worksheet-grid';
export const xlsxAnalysisSourceFixtures = [filename];

export async function checkXlsxAnalysisSource(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const path = join(project,filename);
  const first = unzipSync(readFileSync(path));
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const edit = () => hit('show workbook edit tools','.document-mode[aria-label="编辑"]');
  const close = () => hit('close workbook data and analysis inspector',dialog+' button[aria-label="关闭"]');
  async function inspect() {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('inspect workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show workbook data and analysis records',dialog+' [data-workbook-package-section="data-sources"]');
  }
  async function find(query) {
    await valueOf(dialog+' input[type=search]',query);
    await hit('filter workbook data records',dialog+' button[aria-label="查找"]');
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR ANALYSIS AND MODEL');
  await gridValue('Intake Ledger','A5','Tide gauge');
  await gridValue('Intake Ledger','B5','14');
  await gridValue('Intake Ledger','E9','34');
  await shot('checklist-xlsx-73-saved-worksheet-results');
  await edit();
  await inspect();
  for (const term of ['SUBTOTAL','E9','B5:B7']) await display(row('subtotal'),term);
  for (const term of ['North measurements · Intake Ledger · B5:B7','Witness coverage · Field Notes · A4:A5']) await display(row('consolidation'),term);
  for (const term of ['High water','B5 B6 D9','B5 · 21','B6 · 13']) await display(row('scenario'),term);
  await shot('checklist-xlsx-73-subtotal-consolidation-and-scenario');
  await find('SoundingStations');
  for (const term of ['Power Query','A4:B8','Intake Ledger','SoundingStations']) await display(row('query'),term);
  await shot('checklist-xlsx-73-power-query-result-region');
  await find('field-student-model.data');
  for (const term of ['xl/model/field-student-model.data','application/vnd.openxmlformats-officedocument.model+data','335872'])
    await display(row('data-model'),term);
  await find('DataMashup');
  for (const term of ['customXml/harbor-mashup.xml','0a65d780-d75a-4b80-8520-39de79e67df6']) await display(row('power-query'),term);
  await shot('checklist-xlsx-73-preserved-query-part');
  await find('schemaSounding');
  for (const term of ['Sounding map','schemaSounding','urn:harbor:sounding']) await display(row('xml-map'),term);
  await hit('show exact authored XML Schema content',row('xml-schema')+' summary');
  for (const term of ['<xs:schema','name="code" type="xs:string"','name="depth" type="xs:decimal"'])
    await display(row('xml-schema')+' .workbook-data-source-xml',term);
  await shot('checklist-xlsx-73-xml-schema');
  await find('/h:station/h:depth');
  for (const term of ['xl/worksheet-soundings.xml','calibratedDepth','B5','/h:station/h:depth','decimal']) await display(row('xml-binding'),term);
  await find('/h:station/h:code');
  for (const term of ['xl/tables/mapped-notes.xml','Field Notes','A3:C5','/h:station/h:code','string']) await display(row('xml-binding'),term);
  await shot('checklist-xlsx-73-native-table-column-binding');
  await close();

  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'enable native cell editing');
  await pressEnter('.worksheet-formula > input:first-child','B5');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select local B5 inside the saved results');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue('Intake Ledger','E9','44');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  for (const part of ['customXml/harbor-mashup.xml','xl/model/field-student-model.data','xl/sounding-maps.xml','xl/worksheet-soundings.xml',
    'xl/tables/mapped-notes.xml','xl/cached-query.xml']) assert.deepEqual(saved[part],first[part],part);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','B5','24');
  await gridValue('Intake Ledger','E9','44');
  await shot('checklist-xlsx-73-local-edit-disk-reopened');
  await edit();
  await inspect();
  await find('/h:station/h:code');
  await display(row('xml-binding'),'/h:station/h:code');
  await close();
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-73-desktop-analysis-source-reopened.xlsx'));
  }
  passed('XLSX-P145','XLSX-P234','XLSX-P235','XLSX-P236','XLSX-P237','XLSX-P238','XLSX-P239','XLSX-P240','XLSX-P241','XLSX-P242');
}
