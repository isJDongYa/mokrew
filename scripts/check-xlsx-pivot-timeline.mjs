import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-pivot-timeline');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const workbook='xlsx-121-harbor-native-timeline.xlsx';
const original=readFileSync(join(fixtures,workbook));
const sheetId='workbook:sheet:2';
const cachePart='xl/timelineCaches/inspection-period.xml';
const reportPart='xl/pivotTables/mokrewPivot1.xml';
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
    assert.equal(direct.state().legacyFallbackCount,0);
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  }finally{direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx121-timeline-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,workbook);
  copyFileSync(join(fixtures,workbook),path);
  try{
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Local date window'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,fields)=>(await dispatch('document.preview',{id,...fields})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    for(const [start,end] of intervals)await dispatch('document.command',{id,command:command(start,end)});
    await dispatch('document.save',{id});
    const before=unzipSync(original);
    const after=unzipSync(readFileSync(path));
    const permitted=[cachePart,reportPart,'xl/workbook.xml','xl/worksheets/sheet2.xml'];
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
  }finally{
    await runtime.close();
    if(prior===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
