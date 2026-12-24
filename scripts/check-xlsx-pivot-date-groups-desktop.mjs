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

const file='xlsx-119-harbor-inspection-months.xlsx';
const grid='.worksheet-grid';
const port='Port summary';
const shift='Shift summary';
const source='Source data';
const panel='.sheet-pivot-fields[role=dialog]';
const grouping=panel+' select[aria-label="日期分组"]';
const row=panel+' [data-pivot-axis="row"] select';
const name='.worksheet-formula-editing > input:first-child';
export const xlsxPivotDateGroupFixtures=[file];

export async function checkXlsxPivotDateGroups(context) {
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    savedChecklistSamples,passed,resize,toggleMax,pressEnter,valueOf}=context;
  const filePath=join(project,file);
  const original=unzipSync(readFileSync(filePath));
  const cache=Object.keys(original).find(part=>/^xl\/pivotCache\/[^/]+\.xml$/u.test(part)
    && /<(?:\w+:)?pivotCacheDefinition\b/u.test(Buffer.from(original[part]).toString()));
  assert.ok(cache, 'locate the authored PivotTable cache definition');
  const present=(selector,desc)=>until(()=>evaluate('Boolean('+ui(selector)+')'),desc);
  const edit=()=>hit('enable PivotTable editing tools','.document-mode[aria-label="编辑"]');
  const value=(selector,expected)=>until(()=>evaluate(ui(selector)+'?.value === '+JSON.stringify(expected)),'show selection '+expected);
  async function fields(){
    await present(name,'native worksheet address control appears');
    await pressEnter(name,'A3');
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "A3"'),'select native PivotTable A3');
    await hit('activate Insert tools','[role=tab][aria-label="插入"]');
    await hit('open native field selection','button[aria-label="透视字段布局"]:not(:disabled)');
    await present(row,'wait for populated native fields');
  }
  async function group(unit,cells,screenshot){
    await fields();
    await valueOf(row,'4');
    await present(grouping+':not(:disabled)','the Inspected date field allows grouping');
    await valueOf(grouping,unit);
    await value(grouping,unit);
    await hit('apply the selected date grouping',panel+' button[aria-label="应用透视字段"]:not(:disabled)');
    await until(async()=>{
      if(!await evaluate('Boolean('+ui(panel)+')'))return true;
      assert.match(await evaluate(ui(panel+' [role=status]')+'?.textContent'),/份共享报表/u);
      return false;
    },'native grouping rebuilds the actual grid');
    await gridValue(port,'A3','Inspected');
    for(const [cell,expected] of cells)await gridValue(port,cell,expected);
    await shot(screenshot);
  }
  const months=[['A4','Jan'],['B4','40'],['A5','Feb'],['B5','50'],['A6','Mar'],['A7','Apr'],
    ['B7','60'],['A8','Dec'],['B8','10'],['A9','Grand Total'],['B9','210']];
  await resize(1536,960);
  await openOffice(file,grid);
  await gridValue(source,'E2','2025-12-02');
  await gridValue(source,'E7','2026-04-20');
  await gridValue(port,'A1','HARBOR INSPECTION DATE GROUPS');
  await edit();
  await group('quarters',[['A4','Q1'],['B4','140'],['A6','Q4'],['B6','10']],'checklist-xlsx-119-pivot-quarters');
  await group('years',[['A4','2025'],['B4','10'],['A5','2026'],['B5','200']],'checklist-xlsx-119-pivot-years');
  await group('months',months,'checklist-xlsx-119-pivot-months');
  await saveDocument();

  const saved=unzipSync(readFileSync(filePath));
  for(const part of ['xl/worksheets/sheet1.xml','xl/worksheets/sheet3.xml','xl/styles.xml',
      ...Object.keys(original).filter(name=>name.endsWith('.rels'))]) assert.deepEqual(saved[part],original[part],part);
  const xml=Buffer.from(saved[cache]).toString();
  assert.match(xml,/<fieldGroup base="4"><rangePr groupBy="months" startDate="2025-12-02T00:00:00" endDate="2026-04-20T00:00:00"\/>/u);
  assert.match(xml,/<d v="2026-04-20T00:00:00"\/>/u);
  await reopenSavedOffice(file,grid);
  await gridValue(shift,'B6','210');
  for(const [cell,expected] of months)await gridValue(port,cell,expected);
  await edit();
  await fields();
  await value(row,'4');
  await value(grouping,'months');
  await shot('checklist-xlsx-119-native-date-group-reopened');
  await hit('close the reopened grouping panel',panel+' button[aria-label="关闭"]');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'xlsx-119-desktop-dates-reopened.xlsx'));
  }
  await toggleMax(false);
  passed('XLSX-E213');
}
