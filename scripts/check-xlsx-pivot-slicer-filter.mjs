import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-pivot-slicer-filter');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const workbook='xlsx-121-harbor-pivot-linked-filter.xlsx';
const original=readFileSync(join(fixtures,workbook));
const sheetId='workbook:sheet:2';
const sibling='workbook:sheet:3';
const request={view:'pivotSlicerOptions',sheetId,cell:'A3'};
const cachePart='xl/slicerCaches/mokrewFilter1.xml';
const name='MokrewSlicer1';
const command=(items)=>({kind:'sheet.filterPivotSlicer',sheetId,cachePart,name,items});
const attach=pivotId=>({kind:'sheet.insertPivotSlicer',sheetId,pivotId,field:0,cell:'D3',caption:'Harbor location'});
const grid=sheet=>({view:'grid',sheet,rowStart:3,columnStart:1,rowCount:6,columnCount:3});
const pairs=result=>result.rows.slice(1).map(row=>row.cells.map(cell=>cell.value));
const all=[['North','80'],['South','130'],['Grand Total','210']];
const south=[['South','130'],['Grand Total','130']];
const selected=result=>result.workbook.sheets.find(item=>item.id===sheetId).drawings[0].slicer.items.map(item=>item.selected);
const changed=['xl/pivotTables/echoInkPivot1.xml',cachePart,'xl/worksheets/sheet2.xml'].sort();

test('XLSX E216 selected native slicer items rebuild their connected PivotTable and survive reopening',async()=>{
  const direct=createXlsxDocumentSession(workbook,original);
  try{
    direct.apply(attach(direct.readWorkbookView(request).pivotId));
    assert.throws(()=>direct.apply(command([])),/Select at least one/u);
    assert.throws(()=>direct.apply(command([4])),/available slicer item/u);
    assert.throws(()=>direct.apply({...command([0]),cachePart:'xl/unregistered.xml'}),/not available/u);
    const output=()=>pairs(direct.readWorkbookView(grid(sheetId)));
    assert.deepEqual(output(),all);
    assert.deepEqual(direct.apply(command([0])).changedParts.slice().sort(),changed);
    assert.deepEqual(output(),[['North','80'],['Grand Total','80']]);
    assert.deepEqual(selected(direct.readWorkbookView({view:'workbench'})),[true,false]);
    direct.apply(command([1]));
    assert.deepEqual(output(),south);
    direct.apply(command([0,1]));
    assert.deepEqual(output(),all);
    assert.ok(direct.undo());
    assert.deepEqual(output(),south);
    assert.ok(direct.redo());
    assert.deepEqual(output(),all);
    assert.equal(direct.state().legacyFallbackCount,0);
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  }finally{direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx121-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,workbook);
  copyFileSync(join(fixtures,workbook),path);
  try{
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Local pivot slicer'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,fields)=>(await dispatch('document.preview',{id,...fields})).content;
    const id=await open();
    const active=await preview(id,request);
    await dispatch('document.mode',{id,edit:true});
    await dispatch('document.command',{id,command:attach(active.pivotId)});
    await dispatch('document.save',{id});
    const unfiltered=unzipSync(readFileSync(path));
    for(const items of [[0],[0,1],[1]]) await dispatch('document.command',{id,command:command(items)});
    await dispatch('document.save',{id});
    const filtered=unzipSync(readFileSync(path));
    assert.deepEqual(Object.keys(unfiltered).filter(key=>!Buffer.from(unfiltered[key]).equals(filtered[key])).sort(),changed);
    const text=part=>Buffer.from(filtered[part]).toString();
    assert.match(text(cachePart),/<x14:i x="0" s="0"\/><x14:i x="1" s="1"\/>/u);
    assert.match(text('xl/pivotTables/echoInkPivot1.xml'),/<items count="2"><item x="1"\/><item x="0" h="1"\/><\/items>/u);
    await dispatch('document.discard',{id});
    const reopened=await open();
    assert.deepEqual(pairs(await preview(reopened,grid(sheetId))),south);
    assert.deepEqual(pairs(await preview(reopened,grid(sibling))),[['Dawn','50'],['Dusk','160'],['Grand Total','210']]);
    assert.deepEqual(selected(await preview(reopened,{view:'workbench'})),[false,true]);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-121-native-slicer-filter-reopened.xlsx'));
  }finally{
    await runtime.close();
    if(prior===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
