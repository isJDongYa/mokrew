import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-pivot-slicer-insertion');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const workbook='xlsx-121-harbor-pivot-slicers.xlsx';
const original=readFileSync(join(fixtures,workbook));
const sheet='workbook:sheet:2';
const request={view:'pivotSlicerOptions',sheetId:sheet,cell:'A3'};
const detail={view:'pivotDetails',sheet,cell:'A3'};
const insertion=pivotId=>({kind:'sheet.insertPivotSlicer',sheetId:sheet,pivotId,field:0,cell:'D3',caption:'Harbor location'});
const control='xl/slicers/mokrewSlicer1.xml';
const cache='xl/slicerCaches/mokrewFilter1.xml';
const drawing='xl/drawings/drawing1.xml';

function checkDrawing(result){
  const active=result.workbook.sheets.find(item=>item.id===sheet);
  assert.equal(active.drawings.length,1);
  const view=active.drawings[0];
  assert.deepEqual([view.kind,view.name,view.anchor.from.row,view.anchor.from.column],['slicer','MokrewSlicer1',3,4]);
  assert.equal(view.slicer.caption,'Harbor location');
  assert.deepEqual(view.slicer.items.map(item=>[item.value,item.selected]),[['North',true],['South',true]]);
}
function checkLinked(data){
  assert.equal(data.name,'PortTotals');
  assert.equal(data.slicers.length,1);
  assert.deepEqual(data.slicers[0].references.map(item=>[item.sheetId,item.name,item.sheetName]),[[2,'PortTotals','Port summary']]);
  assert.deepEqual([data.slicers[0].cacheId,data.slicers[0].partPath,data.slicers[0].views[0].partPath],[1,cache,control]);
}

test('XLSX E215 inserts an actual linked PivotTable slicer and DrawingML fallback',async()=>{
  const direct=createXlsxDocumentSession(workbook,original);
  try {
    const choices=direct.readWorkbookView(request);
    assert.deepEqual(choices.fields,['Port','Zone','Shift','Amount','Inspected'].map((name,index)=>({index,name})));
    assert.equal(direct.readWorkbookView({...detail,view:'pivotDetails'}).slicers.length,0);
    const command=insertion(choices.pivotId);
    assert.throws(()=>direct.apply({...command,cell:'No anchor'}),/valid slicer anchor/u);
    assert.ok(direct.apply(command).changed);
    assert.equal(direct.state().legacyFallbackCount,0);
    checkDrawing(direct.readWorkbookView({view:'workbench'}));
    checkLinked(direct.readWorkbookView(detail));
    assert.deepEqual(direct.readWorkbookView(request).fields,choices.fields.slice(1));
    assert.throws(()=>direct.apply(command),/available categorical field/u);
    assert.ok(direct.undo());
    assert.equal(direct.readWorkbookView(detail).slicers.length,0);
    assert.ok(direct.redo());
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  } finally {direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx121-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,workbook);
  copyFileSync(join(fixtures,workbook),path);
  try{
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Native slicer sample'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,fields)=>(await dispatch('document.preview',{id,...fields})).content;
    const id=await open();
    const options=await preview(id,request);
    await dispatch('document.mode',{id,edit:true});
    await dispatch('document.command',{id,command:insertion(options.pivotId)});
    await dispatch('document.save',{id});
    const before=unzipSync(original);
    const after=unzipSync(readFileSync(path));
    for(const key of Object.keys(before).filter(name=>/^xl\/(pivotTables\/|worksheets\/sheet[13]\.xml|styles\.xml|pivotCache\/mokrewRecords1\.xml)/u.test(name)))
      assert.deepEqual(after[key],before[key],key);
    const xml=part=>Buffer.from(after[part]).toString();
    assert.match(xml(cache),/<x14:pivotTable tabId="2" name="PortTotals"\/>/u);
    assert.match(xml(cache),/<x14:tabular pivotCacheId="1"><x14:items count="2"><x14:i x="0" s="1"\/><x14:i x="1" s="1"\/>/u);
    assert.match(xml(control),/<x14:slicer name="MokrewSlicer1" cache="MokrewFilter1" caption="Harbor location"/u);
    assert.match(xml(drawing),/<mc:Choice Requires="a14"><xdr:graphicFrame[^>]*>.*?<a:graphicData uri="http:\/\/schemas.microsoft.com\/office\/drawing\/2010\/slicer"><slc:slicer name="MokrewSlicer1"\/><\/a:graphicData><\/a:graphic><\/xdr:graphicFrame><\/mc:Choice><mc:Fallback>/u);
    await dispatch('document.discard',{id});
    const reopened=await open();
    checkDrawing(await preview(reopened,{view:'workbench'}));
    checkLinked(await preview(reopened,detail));
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-121-native-slicer-reopened.xlsx'));
  }finally{
    await runtime.close();
    if(prior===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
