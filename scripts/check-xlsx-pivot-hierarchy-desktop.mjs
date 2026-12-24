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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const monthly='xlsx-58-pivot-report-formulas.xlsx';
const shipping='xlsx-71-pivot-display-state.xlsx';
export const pivotHierarchyFixtures=[monthly];
export const pivotConnectionFixtures=[shipping];

const grid='.worksheet-grid:not([hidden])';
const name='.worksheet-formula-editing > input:first-child';
const cell=address=>grid+' td[data-cell="'+address+'"]';
const group=(address,expanded)=>cell(address)+' button.worksheet-pivot-group[aria-expanded='+expanded+']';
const filter='.sheet-pivot-field-filter';
const port='Outline report';
const choice=index=>'.worksheet-slicer [role=option][data-slicer-item="'+index+'"]';

export function pivotPointer({until,evaluate,ui,mouseClick}) {
  return async selector=>{
    await until(()=>evaluate('Boolean('+ui(selector)+')'),selector+' exists');
    await evaluate(ui(selector)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await until(()=>evaluate('(()=>{const c='+ui(selector)+'; if (!c) return false; const r=c.getBoundingClientRect(); return c.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))})()'),selector+' accepts pointer');
    await mouseClick(selector);
  };
}

function tools(context) {
  const {hit,evaluate,ui,until,openOffice,resize,project,savedChecklistSamples}=context;
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const click=pivotPointer(context);
  const history=label=>hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  const edit=async file=>{
    await resize(1710,960);
    await openOffice(file,grid);
    await hit('edit the saved report','.document-mode[aria-label="编辑"]');
    await wait(name,'edit mode active');
  };
  const parts=file=>unzipSync(readFileSync(join(project,file)));
  const keep=(file,output)=>{
    if(savedChecklistSamples) copyFileSync(join(project,file),join(savedChecklistSamples,output));
  };
  return {wait,click,history,edit,parts,keep};
}

export async function checkXlsxPivotHierarchy(context) {
  const {gridValue,saveDocument,reopenSavedOffice,shot}=context;
  const {wait,click,history,edit,parts,keep}=tools(context);
  const before=parts(monthly);
  const value=(address,expected)=>gridValue('Reports',address,address.startsWith('B') && /^\d+$/u.test(expected)
    ? Number(expected).toLocaleString('en-US') : expected);
  await edit(monthly);
  await value('B12','49325');
  await value('B2','North');
  await click(group('A7',true));
  await value('A8','Beverages');
  await value('B10','49325');
  await history('撤销');
  await value('B8','10201');
  await history('重做');
  await value('B10','49325');
  await click(group('A7',false));
  await value('B9','10136');
  await click(group('A5',false));
  await value('A6','Produce');
  await value('A7','Fuller');
  await value('B7','18988');
  await value('B14','49325');
  await value('H8','49325');
  await shot('xlsx-099-three-level-page-filter');
  await saveDocument();
  const after=parts(monthly);
  for(const part of Object.keys(before).filter(path=>path.startsWith('xl/pivotCache/'))) assert.deepEqual(after[part],before[part]);
  await reopenSavedOffice(monthly,grid);
  await value('A7','Fuller');
  await value('B14','49325');
  await wait(cell('A6')+' .worksheet-pivot-group[data-expanded=true]','nested group still expanded');
  keep(monthly,'xlsx-099-nested-north.xlsx');
  console.log('XLSX-099: three-level group collapse and expansion, undo/redo, page filter North, adjacent pivot and saved cache verified. Total 49325.');
}

export async function checkXlsxPivotConnections(context) {
  const {gridValue,saveDocument,reopenSavedOffice,shot,pressEnter,hit,ui,evaluate,until}=context;
  const {wait,click,history,edit,parts,keep}=tools(context);
  const before=parts(shipping);
  await edit(shipping);
  await gridValue(port,'D8','750');
  await pressEnter(name,'B5');
  await wait(cell('B5')+'.worksheet-active-cell','select Department in linked PivotTable');
  await hit('show the field commands','[role=tab][aria-label="插入"]');
  await hit('select the linked pivot field','button[aria-label="透视字段筛选"]:not(:disabled)');
  await click(filter+' input[aria-label="East"]');
  await shot('xlsx-099-linked-filter-preview');
  await click(filter+' button[aria-label="应用筛选"]:not(:disabled)');
  await until(()=>evaluate('!'+ui(filter)),'linked selection commits');
  const north=async()=>{
    await gridValue(port,'B5','North');
    await gridValue(port,'C6','February');
    await gridValue(port,'D7','450');
    await wait(choice(1)+'[aria-selected=true]','North slicer selected');
    await wait(choice(0)+'[aria-selected=false]','East slicer unselected');
  };
  await north();
  await history('撤销');
  await gridValue(port,'D8','750');
  await history('重做');
  await north();
  await click('.worksheet-slicer button[aria-label="清除切片筛选"]');
  await gridValue(port,'D8','750');
  await click(choice(1));
  await north();
  await shot('xlsx-099-linked-slicer-chart');
  await gridValue('Compact report','B6','Special');
  await gridValue('Compact report','C7','450');
  await gridValue('Tabular report','C5','East');
  await click(group('C5',true));
  await gridValue('Tabular report','E5','300');
  assert.equal(Number(await gridValue('Tabular report','F5')),45);
  assert.equal(Number((await gridValue('Tabular report','G5')).replace('%','')),40);
  await gridValue('Tabular report','E8','750');
  await shot('xlsx-099-tabular-subtotal');
  await click(group('C5',false));
  await gridValue('Tabular report','D6','200–299');
  await gridValue('Tabular report','E9','750');
  await gridValue(port,'D7','450');
  await saveDocument();
  const after=parts(shipping);
  const chart=Buffer.from(after['xl/charts/chart1.xml']).toString();
  assert.match(chart,/<c:pivotSource>.*ShipmentOutline.*<\/c:pivotSource>/u);
  assert.match(chart,/<c:cat>.*<c:ptCount val="1"\/>.*<c:v>North<\/c:v>.*<\/c:cat>/u);
  assert.match(chart,/<c:val>.*<c:ptCount val="1"\/>.*<c:v>450<\/c:v>.*<\/c:val>/u);
  assert.doesNotMatch(chart,/<c:v>East<\/c:v>/u);
  for (const part of Object.keys(before).filter(path=>/^xl\/(?:pivotCache|timelines|timelineCaches|slicers)\//u.test(path))) {
    assert.deepEqual(after[part],before[part],part);
  }
  await reopenSavedOffice(shipping,grid);
  await north();
  await gridValue('Compact report','C7','450');
  keep(shipping,'xlsx-099-report-and-linked-chart.xlsx');
  console.log('XLSX-099: linked field and slicer filter two reports to North 450, chart series and saved points match, timeline and pivot caches untouched. Tabular group sums 300 and charges 45.');
}
