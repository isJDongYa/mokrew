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

const workbook='xlsx-121-harbor-pivot-slicers.xlsx';
const grid='.worksheet-grid';
const dialog='.sheet-pivot-slicer-editor[role=dialog]';
const slicer='[data-drawing-kind="slicer"] .worksheet-slicer';
const name='.worksheet-formula-editing > input:first-child';
const sheet='Port summary';
export const xlsxPivotSlicerInsertionFixtures=[workbook];

export async function checkXlsxPivotSlicerInsertion(context){
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    savedChecklistSamples,passed,resize,toggleMax,pressEnter,valueOf}=context;
  const target=join(project,workbook);
  const original=unzipSync(readFileSync(target));
  const exists=(selector,expected)=>until(()=>evaluate('Boolean('+ui(selector)+')'),expected);
  const text=(selector,expected)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(expected)+')'),'show '+expected);
  const edit=()=>hit('show worksheet editing actions','.document-mode[aria-label="编辑"]');
  const menu=async()=>{
    await exists(name,'the native name box appears');
    await pressEnter(name,'A3');
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "A3"'),'select the native pivot');
    await hit('select the Insert ribbon','[role=tab][aria-label="插入"]');
    await hit('open native slicer insertion','button[aria-label="插入透视表切片器"]:not(:disabled)');
    await text(dialog+' [role=status]','PortTotals');
  };
  async function check(reading){
    await text(slicer+' .worksheet-slicer-caption','Harbor location');
    const options=await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(slicer+' [role=option]')}))
      .map(item=>[item.textContent,item.getAttribute('aria-selected')])`);
    assert.deepEqual(options,[['North','true'],['South','true']]);
    if(reading)assert.equal(await evaluate(ui(slicer+' [role=listbox]')+'?.getAttribute("aria-readonly")'),'true');
  }

  await resize(1536,960);
  await openOffice(workbook,grid);
  await gridValue(sheet,'A1','HARBOR PIVOT SLICER CONTROL');
  await gridValue(sheet,'B6','210');
  assert.equal(await evaluate('Boolean('+ui(slicer)+')'),false);
  await edit();
  await menu();
  await hit('choose Port',dialog+' input[aria-label="Port"]');
  await hit('customize location and caption',dialog+' details summary');
  await valueOf(dialog+' input[aria-label="锚定单元格"]','D3');
  await valueOf(dialog+' input[aria-label="切片器标题"]','Harbor location');
  await shot('checklist-xlsx-121-new-native-slicer');
  await hit('insert the chosen PivotTable slicer',dialog+' button.primary-button:not(:disabled)');
  await until(async()=>{
    if(!await evaluate('Boolean('+ui(dialog)+')'))return true;
    assert.equal(await evaluate(ui(dialog+' [role=status]')+'.textContent'),'PortTotals');
    return false;
  },'the native slicer has been added to the workbook');
  await check();
  await gridValue(sheet,'B6','210');
  await shot('checklist-xlsx-121-slicer-visible-in-editor');
  await saveDocument();

  const saved=unzipSync(readFileSync(target));
  const scope='xl/slicerCaches/mokrewFilter1.xml';
  const control='xl/slicers/mokrewSlicer1.xml';
  for(const key of ['xl/worksheets/sheet1.xml','xl/worksheets/sheet3.xml','xl/pivotTables/mokrewPivot1.xml','xl/pivotCache/mokrewRecords1.xml'])
    assert.deepEqual(saved[key],original[key],key);
  assert.match(Buffer.from(saved[scope]).toString(),/sourceName="Port"[\s\S]*<x14:pivotTable tabId="2" name="PortTotals"/u);
  assert.match(Buffer.from(saved[control]).toString(),/name="MokrewSlicer1" cache="MokrewFilter1" caption="Harbor location"/u);
  await reopenSavedOffice(workbook,grid);
  await gridValue(sheet,'B6','210');
  await check(true);
  await shot('checklist-xlsx-121-native-slicer-reopened');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(target,join(savedChecklistSamples,'xlsx-121-desktop-slicer-reopened.xlsx'));
  }
  await toggleMax(false);
  passed('XLSX-E215');
}
