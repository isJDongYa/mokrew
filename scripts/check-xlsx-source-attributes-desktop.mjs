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

const filename = 'xlsx-54-estuary-calibration-register.xlsx';
const ledger = 'xl/worksheets/sheet1.xml';
const notes = 'customXml/estuary-notes.data';
const relationshipPart = 'xl/worksheets/_rels/sheet1.xml.rels';
const dialog = '.workbook-compatibility-dialog[open]';
const packageDialog = '.workbook-package-dialog[open]';
const records = dialog+' .workbook-compatibility-records';
const parts = dialog+' .workbook-source-controls > label:nth-child(1) select';
const mode = dialog+' .workbook-source-controls > label:nth-child(2) select';
const attribute = records+' [data-compatibility-category="attribute"]';
const raw = attribute+' .workbook-compatibility-raw';
const grid = '.worksheet-grid';
export const xlsxSourceAttributeFixtures = [filename];

export async function checkXlsxSourceAttributes(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const path = join(project,filename);
  const before = unzipSync(readFileSync(path));
  const expected = new TextDecoder('utf-16le',{fatal:true}).decode(before[notes]).match(/survey:note='([^']+)'/u)[1];
  const find = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const openEdit = () => hit('show the workbook editing ribbon','.document-mode[aria-label="编辑"]');
  const close = modal => hit('close the workbook inspector',modal+' button[aria-label="关闭"]');
  async function tool(label) {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open '+label,'[role=menuitem][aria-label='+JSON.stringify(label)+']');
  }
  async function filter(modal,query) {
    await valueOf(modal+' input[type=search]',query);
    await hit('find XML or relation records',modal+' button[aria-label="查找"]');
  }
  async function source() {
    await tool('源 XML 和兼容性');
    await until(()=>evaluate(ui(parts)+'?.value === "xl/workbook.xml"'),'read the workbook part menu');
    await valueOf(mode,'attributes');
  }
  async function verifyRelationship() {
    await tool('检查工作簿封装');
    await hit('show actual relationship list',packageDialog+' [data-workbook-package-section="relationships"]');
    await filter(packageDialog,'rSurveyNotebook');
    const data = packageDialog+' .workbook-package-records';
    for (const term of ['rSurveyNotebook','External','https://notebook.example/estuary%20calibration',
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink']) await find(data,term);
    await shot('checklist-xlsx-54-source-relationship');
    await close(packageDialog);
  }
  async function verifyNote(openFullValue) {
    await valueOf(parts,notes);
    await filter(dialog,'@survey:note /survey:audit[2] &amp;');
    await find(dialog+' .workbook-compatibility-status','1 条记录');
    await find(attribute+' .workbook-source-attribute-owner','{urn:echoink:estuary:calibration-record}audit');
    await find(attribute+' .workbook-source-attribute-path','/x:worksheet[1]/x:extLst[1]/x:ext[1]/survey:audit[2]');
    assert.equal(await evaluate(ui(attribute+' .workbook-source-attribute-occurrence')+'.textContent'),'2');
    assert.equal(await evaluate(ui(attribute+' .workbook-source-attribute-quote')+'.textContent'),"'");
    assert.equal(await evaluate(ui(raw)+'.textContent'),'f'.repeat(640));
    if (openFullValue) {
      const more = attribute+' button[aria-label="加载更多原值"]';
      for (const length of [4095,8191,expected.length]) {
        await hit('load the next exact source value segment',more);
        await until(()=>evaluate(ui(raw)+'?.textContent.length === '+length),'read source segment up to '+length);
      }
      assert.equal(await evaluate(ui(raw)+'.textContent'),expected);
      await shot('checklist-xlsx-54-authored-long-attribute');
    }
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','ESTUARY CALIBRATION');
  await gridValue('Intake Ledger','D9','94');
  await openEdit();
  await verifyRelationship();
  await source();
  await valueOf(parts,ledger);
  await filter(dialog,'@defaultRowHeight');
  await find(attribute+' .workbook-source-attribute-owner','{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheetFormatPr');
  await find(attribute+' .workbook-compatibility-location','第 2 行');
  assert.equal(await evaluate(ui(raw)+'.textContent'),'15');
  await shot('checklist-xlsx-54-default-row-height-source');
  await verifyNote(true);
  await close(dialog);

  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'editing formula field is writable');
  await pressEnter('.worksheet-formula > input:first-child','B5');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select source-backed cell B5');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue('Intake Ledger','D9','104');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(saved[notes],before[notes]);
  assert.deepEqual(saved[relationshipPart],before[relationshipPart]);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','B5','24');
  await gridValue('Intake Ledger','D9','104');
  await shot('checklist-xlsx-54-native-edit-reopened');
  await openEdit();
  await source();
  await verifyNote(false);
  await shot('checklist-xlsx-54-authored-attribute-reopened');
  await close(dialog);
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-54-desktop-source-attributes-reopened.xlsx'));
  }
  passed('XLSX-V002','XLSX-V004');
}
