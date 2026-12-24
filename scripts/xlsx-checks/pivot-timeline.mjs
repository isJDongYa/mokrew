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
import { documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'pivot-timeline');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
const workbook='xlsx-121-harbor-native-timeline.xlsx';
const original=readFileSync(join(fixtures,workbook));
const sheetId='workbook:sheet:2';
const cachePart='xl/timelineCaches/inspection-period.xml';
const reportPart='xl/pivotTables/echoInkPivot1.xml';
const name='HarborInspectionTimeline';
const grid=sheet=>({view:'grid',sheet,rowStart:3,columnStart:1,rowCount:9,columnCount:3});
const command=(start,end)=>({kind:'sheet.filterPivotTimeline',sheetId,cachePart,name,start,end});
const intervals=[
  ['2026-01-01','2026-02-28',[['2026-01-20T00:00:00','40'],['2026-02-02T00:00:00','20'],['2026-02-20T00:00:00','30'],['Grand Total','90']]],
  ['2026-02-01','2026-04-20',[['2026-02-02T00:00:00','20'],['2026-02-20T00:00:00','30'],['2026-03-02T00:00:00','50'],['2026-04-20T00:00:00','60'],['Grand Total','160']]],
];
const timeline=result=>result.workbook.sheets.find(item=>item.id===sheetId).drawings.find(drawing=>drawing.kind==='timeline').timeline;
const rows=result=>result.rows.slice(1).map(row=>row.cells.map(cell=>cell.value));

test('XLSX E218 native timeline applies a contiguous date range to its bound PivotTable',async()=>{
  const direct=createXlsxDocumentSession(workbook,original);
  try{
    const before=timeline(direct.readWorkbookView({view:'workbench'}));
    assert.equal(before.selectable,true);
    assert.equal(before.selection,undefined);
    assert.equal(rows(direct.readWorkbookView(grid(sheetId))).at(-1)[1],'210');
    assert.throws(()=>direct.apply(command('2026-02-30','2026-03-01')),/valid dates/u);
    assert.throws(()=>direct.apply(command('2026-03-01','2026-01-10')),/contiguous range/u);
    assert.throws(()=>direct.apply(command('2025-11-01','2026-01-01')),/saved timeline bounds/u);
    assert.throws(()=>direct.apply({...command('2026-01-01','2026-02-28'),cachePart:'xl/another-source.xml'}),/timeline is not available/u);
    for(const [start,end,expected] of intervals){
      assert.ok(direct.apply(command(start,end)).changed);
      assert.deepEqual(rows(direct.readWorkbookView(grid(sheetId))),expected);
    }
    assert.ok(direct.undo());
    assert.deepEqual(rows(direct.readWorkbookView(grid(sheetId))),intervals[0][2]);
    assert.ok(direct.redo());
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  }finally{direct.close()}

  await withDocumentWorkspace(checkFiles.output, 'Local date window', async (root, dispatch) => {
    const path=join(root,workbook);
    copyFileSync(join(fixtures,workbook),path);
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,fields)=>(await dispatch('document.preview',{id,...fields})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    for(const [start,end] of intervals)await dispatch('document.command',{id,command:command(start,end)});
    await dispatch('document.save',{id});
    const before=unzipSync(original);
    const after=unzipSync(readFileSync(path));
    const permitted=[cachePart,reportPart,'xl/worksheets/sheet2.xml'];
    assert.deepEqual(Object.keys(before).filter(key=>!Buffer.from(before[key]).equals(after[key])).sort(),permitted.sort());
    const xml=part=>Buffer.from(after[part]).toString();
    assert.match(xml(cachePart),/filterType="dateBetween"[\s\S]*<x15:selection startDate="2026-02-01T00:00:00" endDate="2026-04-20T00:00:00"\/>/u);
    assert.match(xml(reportPart),/<filters count="1"><filter fld="4" type="dateBetween" id="0" name="MokrewTimelineRange">/u);
    assert.match(xml(reportPart),/operator="greaterThanOrEqual" val="46054"/u);
    await dispatch('document.discard',{id});
    const reopened=await open();
    const updated=timeline(await preview(reopened,{view:'workbench'}));
    assert.equal(updated.selectable,true);
    assert.deepEqual(updated.selection,{start:'2026-02-01T00:00:00',end:'2026-04-20T00:00:00'});
    assert.deepEqual(rows(await preview(reopened,grid(sheetId))),intervals[1][2]);
    assert.equal(rows(await preview(reopened,grid('workbook:sheet:3'))).at(-1)[1],'210');
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-121-native-timeline-reopened.xlsx'));
  });
});
