import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-pivot-revision');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const workbook='xlsx-117-shared-harbor-pivot.xlsx';
const source=readFileSync(join(fixtures,workbook));
const sourceId='workbook:sheet:1';
const portId='workbook:sheet:2';
const shiftId='workbook:sheet:3';
const working={view:'pivotRevision',sheetId:portId,cell:'A3'};
const grid=sheet=>({view:'grid',sheet,rowStart:3,columnStart:1,rowCount:10,columnCount:6});
const savedCache='xl/pivotCache/mokrewCache1.xml';
const savedRecords='xl/pivotCache/mokrewRecords1.xml';
const table=at=>'xl/pivotTables/mokrewPivot'+at+'.xml';
const cells=data=>Object.fromEntries(data.rows.flatMap(row=>row.cells.map(({ref,value})=>[ref,value])));
const setValue={kind:'sheet.setCell',sheet:sourceId,cell:'D2',value:70};
const edit=({id})=>({kind:'sheet.revisePivotFields',sheetId:portId,pivotId:id,rowField:1,columnField:2,valueField:3,subtotal:'average'});
const refresh=({id})=>({kind:'sheet.refreshPivotCache',sheetId:portId,pivotId:id});

test('XLSX E210–E212/E214 native PivotTable axes, measure aggregation and shared-cache refresh',async()=>{
  const direct=createXlsxDocumentSession(workbook,source);
  try {
    const original=direct.readWorkbookView(working);
    assert.deepEqual(original.dependentReports,['PortTotals','ShiftTotals']);
    assert.deepEqual([original.cacheId,original.cachePart,original.records],[1,savedCache,6]);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).B6,'210');
    const {id}=original;
    direct.apply({kind:'sheet.setCell',sheet:portId,cell:'D4',value:'Human entry'});
    assert.throws(()=>direct.apply(edit(original)),/Occupied pivot destination D4/u);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D4,'Human entry');
    assert.ok(direct.undo());
    assert.ok(direct.apply(edit(original)).changed);
    assert.deepEqual(direct.readWorkbookView(working),{...original,range:'A3:D7',rows:1,columns:2,subtotal:'average'});
    const introduced=cells(direct.readWorkbookView(grid(portId)));
    assert.deepEqual([introduced.A4,introduced.B4,introduced.C4,introduced.D7],['Zone','Dawn','Dusk','35']);
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'210');
    assert.ok(direct.apply(setValue).changed);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'35','source edits do not silently refresh the shared cache');
    assert.ok(direct.apply(refresh({id})).changed);
    assert.equal(direct.state().legacyFallbackCount,0);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'45');
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'270');
    assert.ok(direct.undo());
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'35');
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'210');
    assert.ok(direct.redo());
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'270');
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  } finally {direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx117-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,workbook);
  copyFileSync(join(fixtures,workbook),path);
  try{
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Shared workbook source'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,fields)=>(await dispatch('document.preview',{id,...fields})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    const info=await preview(id,working);
    for(const command of [edit(info),setValue,refresh(info)]) await dispatch('document.command',{id,command});
    await dispatch('document.save',{id});
    const original=unzipSync(source);
    const saved=unzipSync(readFileSync(path));
    const unchanged=['[Content_Types].xml','xl/styles.xml',...Object.keys(original).filter(name=>name.endsWith('.rels'))];
    for(const part of unchanged) assert.deepEqual(saved[part],original[part],part);
    const xml=part=>Buffer.from(saved[part]).toString();
    assert.match(xml(savedCache),/recordCount="6"/u);
    assert.match(xml(savedRecords),/count="6"/u);
    assert.match(xml(table(1)),/cacheId="1"/u);
    assert.match(xml(table(2)),/cacheId="1"/u);
    assert.match(xml(table(1)),/<rowFields count="1"><field x="1"\/><\/rowFields>/u);
    assert.match(xml(table(1)),/<colFields count="1"><field x="2"\/><\/colFields>/u);
    assert.match(xml(table(1)),/subtotal="average"/u);
    assert.match(xml(table(2)),/subtotal="sum"/u);
    await dispatch('document.discard',{id});
    const reopened=await open();
    const reloaded=await preview(reopened,working);
    assert.deepEqual([reloaded.cacheId,reloaded.rows,reloaded.columns,reloaded.subtotal,reloaded.dependentReports],
      [1,1,2,'average',['PortTotals','ShiftTotals']]);
    const port=cells(await preview(reopened,grid(portId)));
    const shift=cells(await preview(reopened,grid(shiftId)));
    assert.deepEqual([port.B5,port.D5,port.D7,shift.B4,shift.B6],['70','50','45','110','270']);
    for(const report of [port,shift])assert.equal(report.A12,'Retain this unrelated report note');
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-117-native-shared-pivot-reopened.xlsx'));
  }finally{
    await runtime.close();
    if(prior===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
