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

const transitional='xlsx-110-transitional-element-catalog.xlsx';
const strict='xlsx-110-strict-element-catalog.xlsx';
const worksheet='xl/worksheets/sheet1.xml';
const transNamespace='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const strictNamespace='http://purl.oclc.org/ooxml/spreadsheetml/main';
const survey='urn:echoink:worksheet:catalog-evidence';
const grid='.worksheet-grid';
const dialog='.workbook-compatibility-dialog[open]';
const status=dialog+' .workbook-compatibility-status';
const parts=dialog+' .workbook-source-controls > label:nth-child(1) select';
const mode=dialog+' .workbook-source-controls > label:nth-child(2) select';
const records=dialog+' .workbook-compatibility-records';
const row=records+' [data-compatibility-category="node"]';
const raw=row+' .workbook-compatibility-raw';
const dataPath='/x:worksheet[1]/x:sheetData[1]/x:row[1]';
const fallbackPath=dataPath+'/mc:AlternateContent[1]/mc:Fallback[1]/x:c[1]';
const activePath=dataPath+'/mc:AlternateContent[1]/mc:Choice[2]/x:c[1]';
const standardPath=dataPath+'/x:c[1]';
const observation='/x:worksheet[1]/x:extLst[1]/x:ext[1]/survey:extension[1]/survey:observation[2]';
const nameBox='.worksheet-formula-editing > input:first-child';
const formulaBar='.worksheet-formula-editing > .worksheet-formula-input';
export const xlsxSourceElementFixtures=[transitional,strict];

export async function checkXlsxSourceElements(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,
    savedChecklistSamples,ui,pressEnter,passed,gridValue}=context;
  const has=(selector,text)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(text)+')'),'show '+text);
  const edit=()=>hit('show workbook editing tools','.document-mode[aria-label="编辑"]');
  const close=()=>hit('close native source inspection',dialog+' button[aria-label="关闭"]');
  async function filter(query,count) {
    await valueOf(dialog+' input[type=search]',query);
    await hit('filter exact authored elements',dialog+' button[aria-label="查找"]');
    await has(status,count+' 条记录');
  }
  async function source() {
    await hit('open File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open the native XML view','[role=menuitem][aria-label="源 XML 和兼容性"]');
    await until(()=>evaluate(ui(parts)+'?.value === "xl/workbook.xml"'),'load the workbook XML parts');
    await valueOf(mode,'nodes');
    await valueOf(parts,worksheet);
  }
  async function one(path,name,text) {
    await filter('name='+name+' path='+path,1);
    await has(row+' .workbook-source-element-path',path);
    await has(row,name);
    await has(raw,text);
    const label=await evaluate(ui(row+' .workbook-compatibility-location')+'?.textContent');
    assert.match(label,/第 \d+ 行 · 第 \d+ 列/u);
    const id=await evaluate(ui(row+' .workbook-compatibility-identity')+'?.textContent');
    assert.match(id,/^xlsx:xml:xl\/worksheets\/sheet1.xml#\d+-\d+$/u);
  }
  async function changeTitle(sheet,value) {
    await until(()=>evaluate('Boolean('+ui(formulaBar+':not([readonly]):not(:disabled)')+')'),'enable native cell editing');
    await pressEnter(nameBox,'A1');
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "A1"'),'select the active A1 cell');
    await pressEnter(formulaBar,value);
    await gridValue(sheet,'A1',value);
    await saveDocument();
  }

  const transPath=join(project,transitional);
  const transSource=unzipSync(readFileSync(transPath));
  const authored=Buffer.from(transSource[worksheet]).toString();
  const long=Array.from(authored.matchAll(/<survey:observation>[\s\S]*?<\/survey:observation>/gu))[1][0];
  await openOffice(transitional,grid);
  await gridValue('Intake Ledger','A1','OXBOW SCHEMA ELEMENT REGISTER');
  await edit();
  await source();
  await filter('A1',4);
  const occurrences=await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(row+' .workbook-source-element-path')})).map(item=>item.textContent)`);
  assert.equal(new Set(occurrences).size,4);
  assert.ok(occurrences.includes(fallbackPath)&&occurrences.includes(activePath));
  await shot('checklist-xlsx-110-authored-occurrences');
  await one(activePath,'{'+transNamespace+'}c','OXBOW SCHEMA ELEMENT REGISTER');
  await one(fallbackPath,'{'+transNamespace+'}c','XLSX SOURCE RETAINS INACTIVE FALLBACK');
  await has(row+' .workbook-source-element-parent','{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback');
  await one(observation,'{'+survey+'}observation','<survey:observation>');
  await has(row+' .workbook-source-element-occurrence','2');
  await has(row+' .workbook-source-element-parent','{'+survey+'}extension');
  assert.equal(await evaluate(ui(raw)+'.textContent.length'),640);
  for(const length of [4095,8191,long.length]) {
    await hit('load an exact element source segment',row+' button[aria-label="加载更多原值"]:not(:disabled)');
    await until(()=>evaluate(ui(raw)+'?.textContent.length === '+length),'load the segment ending at '+length);
  }
  assert.equal(await evaluate(ui(raw)+'.textContent'),long);
  await shot('checklist-xlsx-110-authored-extension-source');
  await close();
  await changeTitle('Intake Ledger','OXBOW SCHEMA ELEMENT REGISTER VERIFIED');
  await reopenSavedOffice(transitional,grid);
  await gridValue('Intake Ledger','A1','OXBOW SCHEMA ELEMENT REGISTER VERIFIED');
  await edit();
  await source();
  await one(activePath,'{'+transNamespace+'}c','OXBOW SCHEMA ELEMENT REGISTER VERIFIED');
  await one(fallbackPath,'{'+transNamespace+'}c','XLSX SOURCE RETAINS INACTIVE FALLBACK');
  await shot('checklist-xlsx-110-transitional-native-edits-and-reopen');
  await close();
  const transSaved=unzipSync(readFileSync(transPath));
  assert.deepEqual(transSaved['xl/worksheets/sheet2.xml'],transSource['xl/worksheets/sheet2.xml']);
  assert.ok(Buffer.from(transSaved[worksheet]).toString().includes(long));
  await toggleMax(false);

  const strictPath=join(project,strict);
  const strictSource=unzipSync(readFileSync(strictPath));
  await openOffice(strict,grid);
  await gridValue('Formula checks','A1','STRICT SCHEMA ELEMENT REGISTER');
  await edit();
  await source();
  await one(standardPath,'{'+strictNamespace+'}c','STRICT SCHEMA ELEMENT REGISTER');
  await filter('name={'+transNamespace+'}c path='+standardPath,0);
  await close();
  await changeTitle('Formula checks','STRICT SCHEMA ELEMENT REGISTER VERIFIED');
  await reopenSavedOffice(strict,grid);
  await gridValue('Formula checks','A1','STRICT SCHEMA ELEMENT REGISTER VERIFIED');
  await edit();
  await source();
  await one(standardPath,'{'+strictNamespace+'}c','STRICT SCHEMA ELEMENT REGISTER VERIFIED');
  await shot('checklist-xlsx-110-strict-native-edit-reopened');
  await close();
  const strictSaved=unzipSync(readFileSync(strictPath));
  for(const part of Object.keys(strictSource).filter(item=>item.includes('pivot')||item==='xl/styles.xml'))
    assert.deepEqual(strictSaved[part],strictSource[part],part);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    for(const [variant,from] of [['transitional',transPath],['strict',strictPath]])
      copyFileSync(from,join(savedChecklistSamples,'xlsx-110-desktop-'+variant+'-reopened.xlsx'));
  }
  await toggleMax(false);
  passed('XLSX-V003');
}
