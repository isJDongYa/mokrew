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

const filename = 'xlsx-59-harbor-archive-objects.xlsm';
const dialog = '.workbook-package-dialog[open]';
const records = dialog + ' .workbook-package-records';
const row = key => records + ' [data-workbook-embedded-object="' + key + '"]';
const grid = '.worksheet-grid';
export const xlsxEmbeddedObjectFixtures = [filename];

export async function checkXlsxEmbeddedObjects(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const file = join(project,filename);
  const original = unzipSync(readFileSync(file));
  const displays = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'display '+value);
  const edit = () => hit('show the workbook editing ribbon','.document-mode[aria-label="编辑"]');
  const close = () => hit('close workbook package inspection',dialog + ' button[aria-label="关闭"]');
  async function objects() {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('inspect workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show workbook embedded objects',dialog+' [data-workbook-package-section="objects"]');
  }
  async function image(key) {
    const card = row(key);
    await hit('open the saved '+key+' image',card+' button[aria-label="预览后备图"]');
    const selector = card+' img';
    await until(()=>evaluate(ui(selector)+'?.naturalWidth === 164 && '+ui(selector)+'?.naturalHeight === 94'),'paint the '+key+' image from the workbook');
    const color = await evaluate(`(() => {
      const canvas = document.createElement('canvas');
      canvas.width = 164; canvas.height = 94;
      const painter = canvas.getContext('2d');
      painter.drawImage(${ui(selector)},0,0);
      return Array.from(painter.getImageData(2,2,1,1).data);
    })()`);
    const expected = { ole: [53,90,112,255], ink: [143,85,47,255], diagram: [71,101,74,255] };
    assert.deepEqual(color,expected[key]);
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR OBJECT ARCHIVE');
  await gridValue('Intake Ledger','D2','Tide reference');
  assert.equal(await evaluate(ui('td[data-cell="D2"]')+'.textContent'),' Tide reference');
  await gridValue('Intake Ledger','D3','13.125');
  await gridValue('Intake Ledger','B5','14');
  await gridValue('Intake Ledger','D9','94');
  await shot('checklist-xlsx-59-office-cached-values');
  await edit();
  await objects();
  const control = row('control');
  for (const value of ['Readings approval','1044',"'Intake Ledger'!$B$5",'Checkbox','width:92pt','hidden',
    '{D7053240-CE69-11CD-A777-00DD01143C57}','persistStream']) await displays(control,value);
  await hit('inspect actual links for the legacy control',control+' summary');
  await displays(control,'xl/activeX/activeX1.bin');
  await shot('checklist-xlsx-59-control-link-and-class');
  await hit('collapse control relationships', control+' summary');
  const ole = row('ole');
  for (const value of ['OLE 对象','rGateResult','xl/embeddings/gate-results.bin','xl/media/gate-results.png']) await displays(ole,value);
  await hit('inspect worksheet native OLE relationships',ole+' summary');
  await displays(ole,'xl/worksheets/sheet1.xml');
  await hit('collapse OLE relationships',ole+' summary');
  await image('ole');
  await shot('checklist-xlsx-59-ole-rendered-fallback');
  await displays(row('legacy-drawing'),'xl/drawings/archive.vml');
  for (const value of ['B6','_x0000_s1046','visible','1, 14, 5, 9, 3, 15, 7, 11']) await displays(row('note'),value);
  await displays(row('ink'),'xl/ink/field-mark.ink');
  await image('ink');
  await image('diagram');
  await shot('checklist-xlsx-59-diagram-and-ink-fallback');
  const connection = row('connection');
  await displays(connection,'Legacy meter readings from the restricted harbor archive');
  await displays(connection,'xl/connections.xml');
  await shot('checklist-xlsx-59-offline-connection');
  await close();

  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'editing formula field is usable');
  await pressEnter('.worksheet-formula > input:first-child','B5');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select native cell B5');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue('Intake Ledger','D9','104');
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  for (const part of ['xl/activeX/activeX1.bin','xl/embeddings/gate-results.bin','xl/connections.xml','xl/drawings/archive.vml',
    'xl/archive-comments.xml','xl/media/gate-results.png','xl/media/ink-fallback.png','xl/media/diagram-fallback.png',
    'xl/worksheets/_rels/sheet1.xml.rels']) assert.deepEqual(saved[part],original[part]);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','B5','24');
  await gridValue('Intake Ledger','D9','104');
  await gridValue('Intake Ledger','D3','13.125');
  await edit();
  await objects();
  await displays(row('note'),'B6');
  await displays(row('control'),'xl/activeX/activeX1.xml');
  await image('ole');
  await shot('checklist-xlsx-59-object-after-disk-reopen');
  await close();
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'xlsx-59-desktop-embedded-objects-reopened.xlsm'));
  }
  passed('XLSX-P264','XLSX-P265','XLSX-P266','XLSX-P267','XLSX-P268','XLSX-P269','XLSX-P270',
    'XLSX-P271','XLSX-P272','XLSX-P273','XLSX-P274');
}
