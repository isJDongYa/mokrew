import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-pivot-date-groups');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const workbook='xlsx-119-harbor-inspection-months.xlsx';
const original=readFileSync(join(fixtures,workbook));
const port='workbook:sheet:2';
const shift='workbook:sheet:3';
const fields={view:'pivotRevision',sheetId:port,cell:'A3'};
const details={view:'pivotDetails',sheet:port,cell:'A3'};
const sheet=which=>({view:'grid',sheet:which,rowStart:3,columnStart:1,rowCount:10,columnCount:3});
const cachePart='xl/pivotCache/echoInkCache1.xml';
const tablePart='xl/pivotTables/echoInkPivot1.xml';
const classify=(pivotId,unit)=>({kind:'sheet.revisePivotFields',sheetId:port,pivotId,rowField:4,columnField:null,valueField:3,subtotal:'sum',
  grouping:unit?{field:4,unit}:null});
const pairs=data=>data.rows.filter(row=>row.index>=4&&row.index<12).map(row=>row.cells.map(cell=>cell.value));
const byMonth=[['Jan','40'],['Feb','50'],['Mar','50'],['Apr','60'],['Dec','10'],['Grand Total','210']];

test('XLSX E213 date periods are published as native cache field groups',async()=>{
  const direct=createXlsxDocumentSession(workbook,original);
  try{
    const state=direct.readWorkbookView(fields);
    assert.deepEqual(state.dateFields,[4]);
    assert.equal(state.grouping,null);
    const read=()=>pairs(direct.readWorkbookView(sheet(port)));
    const {id}=state;
    assert.throws(()=>direct.apply({...classify(id,'months'),grouping:{field:0,unit:'months'}}),/valid calendar entries/u);
    direct.apply(classify(id,'quarters'));
    assert.deepEqual(read(),[['Q1','140'],['Q2','60'],['Q4','10'],['Grand Total','210']]);
    direct.apply(classify(id,'years'));
    assert.deepEqual(read(),[['2025','10'],['2026','200'],['Grand Total','210']]);
    direct.apply(classify(id,null));
    assert.equal(direct.readWorkbookView(fields).grouping,null);
    assert.deepEqual(read()[0],['2025-12-02T00:00:00','10']);
    direct.apply(classify(id,'months'));
    assert.deepEqual(read(),byMonth);
    assert.ok(direct.undo());
    assert.equal(direct.readWorkbookView(fields).grouping,null);
    assert.ok(direct.redo());
    assert.deepEqual(read(),byMonth);
    assert.equal(direct.state().legacyFallbackCount,0);
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  }finally{direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx119-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,workbook);
  copyFileSync(join(fixtures,workbook),path);
  try{
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Dated harbor inspections'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,fields)=>(await dispatch('document.preview',{id,...fields})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    const initial=await preview(id,fields);
    for(const command of [classify(initial.id,'quarters'),classify(initial.id,'years'),classify(initial.id,'months')])
      await dispatch('document.command',{id,command});
    await dispatch('document.save',{id});
    const before=unzipSync(original),after=unzipSync(readFileSync(path));
    for(const part of ['[Content_Types].xml','xl/styles.xml','xl/worksheets/sheet1.xml','xl/worksheets/sheet3.xml',
      ...Object.keys(before).filter(name=>name.endsWith('.rels'))]) assert.deepEqual(after[part],before[part],part);
    const xml=part=>Buffer.from(after[part]).toString();
    assert.match(xml(cachePart),/<d v="2025-12-02T00:00:00"\/>/u);
    assert.match(xml(cachePart),/<fieldGroup base="4"><rangePr groupBy="months" startDate="2025-12-02T00:00:00" endDate="2026-04-20T00:00:00"\/><groupItems count="14">/u);
    assert.match(xml(tablePart),/<rowFields count="1"><field x="4"\/><\/rowFields>/u);
    assert.match(xml(tablePart),/<items count="5"><item x="1"\/><item x="2"\/><item x="3"\/><item x="4"\/><item x="12"\/><\/items>/u);
    await dispatch('document.discard',{id});
    const reopened=await open();
    assert.deepEqual((await preview(reopened,fields)).grouping,{field:4,unit:'months'});
    const info=await preview(reopened,details);
    assert.equal(info.groups[0].range.kind,'months');
    assert.deepEqual(info.groups[0].items.slice(1,5),['Jan','Feb','Mar','Apr']);
    assert.deepEqual(pairs(await preview(reopened,sheet(port))),byMonth);
    try{
      await dispatch('document.mode',{id:reopened,edit:true});
      await dispatch('document.command',{id:reopened,command:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'D2',value:70}});
      await dispatch('document.command',{id:reopened,command:{kind:'sheet.refreshPivotCache',sheetId:port,pivotId:initial.id}});
      assert.equal((await preview(reopened,fields)).grouping.unit,'months');
      assert.deepEqual(pairs(await preview(reopened,sheet(port))).slice(-2),[['Dec','70'],['Grand Total','270']]);
      assert.deepEqual(pairs(await preview(reopened,sheet(shift))).slice(-1),[['Grand Total','270']]);
    }finally{
      await dispatch('document.discard',{id:reopened});
    }
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-119-native-dates-reopened.xlsx'));
  }finally{
    await runtime.close();
    if(prior===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
