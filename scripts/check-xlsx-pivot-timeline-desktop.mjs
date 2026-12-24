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
import { pivotPointer } from './check-xlsx-pivot-hierarchy-desktop.mjs';
import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const workbook='xlsx-121-harbor-native-timeline.xlsx';
const grid='.worksheet-grid';
const timeline='[data-drawing-kind="timeline"] .worksheet-timeline';
const sheet='Port summary';
const state='xl/timelineCaches/inspection-period.xml';
const report='xl/pivotTables/echoInkPivot1.xml';
const start=timeline+' input[aria-label="起始日期"]';
const end=timeline+' input[aria-label="截止日期"]';
const apply=timeline+' button[aria-label="应用日期范围"]';
export const xlsxPivotTimelineFixtures=[workbook];

export async function checkXlsxPivotTimeline(context) {
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    savedChecklistSamples,passed,resize,toggleMax,valueOf}=context;
  const target=join(project,workbook);
  const original=unzipSync(readFileSync(target));
  const show=(selector,text)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(text)+')'),'show '+text);
  const range=(from,to)=>show(timeline+' [role=status]',from+' — '+to);
  async function choose(from,to,totalRow,total){
    await valueOf(start,from);
    await valueOf(end,to);
    await hit('apply the native timeline date range',apply+':not(:disabled)');
    await range(from,to);
    await gridValue(sheet,'B'+totalRow,total);
  }

  await resize(1536,960);
  await openOffice(workbook,grid);
  await gridValue(sheet,'A1','HARBOR INSPECTION NATIVE TIMELINE');
  await gridValue(sheet,'B10','210');
  await show(timeline+' .worksheet-timeline-caption','Harbor inspection window');
  await range('2025-12-02','2026-04-20');
  assert.equal(await evaluate('Boolean('+ui(start)+')'),false);
  await hit('enable worksheet editing','.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(start)+' && '+ui(end)+')'),'reveal date controls in editable worksheet');
  await valueOf(start,'2026-04-20');
  await valueOf(end,'2026-01-01');
  await until(()=>evaluate(ui(apply)+'?.disabled === true'),'reject a reversed date range');
  await choose('2026-01-01','2026-02-28',7,'90');
  await gridValue(sheet,'A4','2026-01-20T00:00:00');
  await gridValue(sheet,'A7','Grand Total');
  await shot('checklist-xlsx-121-timeline-first-selection');
  await choose('2026-02-01','2026-04-20',8,'160');
  await gridValue(sheet,'A4','2026-02-02T00:00:00');
  await gridValue(sheet,'A7','2026-04-20T00:00:00');
  const bar=await evaluate('getComputedStyle('+ui(timeline+' .worksheet-timeline-track')+').backgroundImage');
  assert.match(bar,/linear-gradient/u);
  await shot('checklist-xlsx-121-timeline-linked-result');
  await gridValue('Shift summary','B6','210');
  await gridValue(sheet,'B8','160');
  await saveDocument();

  const saved=unzipSync(readFileSync(target));
  for(const part of ['xl/worksheets/sheet1.xml','xl/worksheets/sheet3.xml','xl/styles.xml','xl/timelines/inspection-window.xml',
    'xl/drawings/drawing1.xml','xl/pivotTables/echoInkPivot2.xml','xl/pivotCache/echoInkCache1.xml','xl/pivotCache/echoInkRecords1.xml'])
    assert.deepEqual(saved[part],original[part],part);
  assert.match(Buffer.from(saved[state]).toString(),/<x15:selection startDate="2026-02-01T00:00:00" endDate="2026-04-20T00:00:00"\/>/u);
  assert.match(Buffer.from(saved[report]).toString(),/<filter fld="4" type="dateBetween" id="0" name="MokrewTimelineRange">/u);
  await reopenSavedOffice(workbook,grid);
  await gridValue(sheet,'B8','160');
  await range('2026-02-01','2026-04-20');
  await shot('checklist-xlsx-121-timeline-range-reopened');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(target,join(savedChecklistSamples,'xlsx-121-desktop-timeline-reopened.xlsx'));
  }
  await hit('edit the saved timeline report','.document-mode[aria-label="编辑"]');
  const names='.worksheet-formula-editing > input:first-child';
  await until(()=>evaluate('Boolean('+ui(names)+')'),'report editor ready');
  await context.pressEnter(names,'A3');
  await hit('show pivot commands','[role=tab][aria-label="插入"]');
  await hit('filter dates from the field list','button[aria-label="透视字段筛选"]:not(:disabled)');
  const pointer=pivotPointer(context);
  const panel='.sheet-pivot-field-filter';
  const option=day=>panel+' input[aria-label="'+day+'T00:00:00"]';
  const commit=panel+' button[aria-label="应用筛选"]';
  await until(()=>evaluate(ui(option('2026-01-20'))+'?.checked===false && '+ui(option('2026-02-02'))+'?.checked===true'),
    'field choices reflect the current timeline');
  await pointer(option('2026-03-02'));
  await show(panel+' [role=status]','连续');
  assert.equal(await evaluate(ui(commit)+'.disabled'),true);
  await pointer(option('2026-03-02'));
  await pointer(option('2026-02-02'));
  await pointer(commit+':not(:disabled)');
  await range('2026-02-20','2026-04-20');
  await gridValue(sheet,'A4','2026-02-20T00:00:00');
  await shot('xlsx-099-field-to-timeline');
  await saveDocument();
  await reopenSavedOffice(workbook,grid);
  await range('2026-02-20','2026-04-20');
  await gridValue(sheet,'A4','2026-02-20T00:00:00');
  if(savedChecklistSamples)copyFileSync(target,join(savedChecklistSamples,'xlsx-099-timeline-field-reopened.xlsx'));
  await hit('allow clearing the connected timeline','.document-mode[aria-label="编辑"]');
  const clear=timeline+' button[aria-label="清除日期筛选"]';
  await hit('clear the date filter',clear+':not(:disabled)');
  await range('2025-12-02','2026-04-20');
  await gridValue(sheet,'B10','210');
  await until(()=>evaluate(ui(clear)+'?.disabled===true'),'disable clear after filter removal');
  await saveDocument();
  const cleared=unzipSync(readFileSync(target));
  assert.doesNotMatch(Buffer.from(cleared[state]).toString(),/<(?:\w+:)?selection\b/u);
  assert.doesNotMatch(Buffer.from(cleared[report]).toString(),/MokrewTimelineRange/u);
  await reopenSavedOffice(workbook,grid);
  await range('2025-12-02','2026-04-20');
  await gridValue(sheet,'B10','210');
  await shot('xlsx-121-timeline-cleared-reopened');
  console.log('XLSX-099: date members mirror timeline bounds, reject gaps and save a narrower connected date range.');
  await toggleMax(false);
  passed('XLSX-E218');
}
