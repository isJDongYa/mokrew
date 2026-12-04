import assert from 'node:assert/strict';
import { copyFileSync,existsSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-offline-formulas');
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const native='node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/';
const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,native,'session.js')).href);
const {calculateXlsxWorkbook}=await import(pathToFileURL(join(tree,native,'spreadsheet/formulaCalculation.js')).href);
const filename='xlsx-94-offline-formulas.xlsx';
const parts=['xl/externalLinks/upstream.xml','xl/externalLinks/_rels/upstream.xml.rels','xl/volatile-readings.xml'];
const grid={view:'grid',sheet:'workbook:sheet:1',rowStart:2,rowCount:7,columnStart:6,columnCount:1};
const audit={view:'formulaAudit',direction:'precedents',sheet:grid.sheet,cell:'F3'};
const check=(projection,local)=>assert.deepEqual(projection.rows.map(({cells:[cell]})=>[cell.ref,cell.value,cell.offlineFormula]),[
  ['F2','27.625',{state:'cached',sources:['[1]North Station']}],
  ['F3','Gauge snapshot 18:05 UTC',{state:'cached',sources:['WEBSERVICE']}],
  ['F4','11.75',{state:'cached',sources:['RTD']}],
  ['F5','424.32',{state:'cached',sources:['STOCKHISTORY']}],
  ['F6','',{state:'pending',sources:['WEBSERVICE']}],
  ['F7','7',undefined],['F8',String(local),undefined],
]);
const versionNode=(xml,reference)=>new RegExp('<x:c r="'+reference+'"[^>]*>.*?<\\/x:c>','su').exec(xml)?.[0];

test('XLSX P211 and V399 distinguish origination and cache state for unavailable external formula sources',async()=>{
  const fixture=join(fixtures,filename);
  const original=readFileSync(fixture);
  assert.equal(existsSync('/fixture/absent/North Station Readings.xlsx'),false);
  const uncompensated=calculateXlsxWorkbook(original);
  for(const reference of ['F2','F3','F4','F5','F6']) {
    assert.deepEqual(uncompensated.value(grid.sheet,reference),{kind:'error',code:'#BLOCKED!'});
  }
  assert.deepEqual(uncompensated.value(grid.sheet,'F7'),{kind:'number',value:7});
  const direct=createXlsxDocumentSession(fixture,original);
  try {
    check(direct.readWorkbookView(grid),26);
    assert.deepEqual(direct.readWorkbookView(audit).offlineFormula,{state:'cached',sources:['WEBSERVICE']});
    assert.equal(direct.readWorkbookView({...audit,cell:'F7'}).offlineFormula,undefined);
    assert.equal(direct.apply({kind:'workbook.recalculate'}).changed,false);
    assert.equal(direct.state().legacyFallbackCount,0);
    check(direct.readWorkbookView(grid),26);
  } finally {direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx94-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,filename);
  copyFileSync(fixture,path);
  try {
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Offline formula witnesses'});
    const call=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await call('document.open',{path})).id;
    const preview=async(id,request)=>(await call('document.preview',{id,...request})).content;
    const id=await open();
    check(await preview(id,grid),26);
    await call('document.mode',{id,edit:true});
    await call('document.command',{id,command:{kind:'sheet.setCell',sheet:grid.sheet,cell:'B5',value:24}});
    await call('document.command',{id,command:{kind:'workbook.recalculate'}});
    check(await preview(id,grid),36);
    await call('document.save',{id});
    const authored=unzipSync(original);
    const saved=unzipSync(readFileSync(path));
    const sheet='xl/worksheets/sheet1.xml';
    const decode=new TextDecoder();
    const prior=decode.decode(authored[sheet]);
    const next=decode.decode(saved[sheet]);
    for(const reference of ['F2','F3','F4','F5','F6','F7']) {
      assert.ok(versionNode(prior,reference));
      assert.equal(versionNode(next,reference),versionNode(prior,reference),reference);
    }
    assert.match(versionNode(next,'F8'),/<x:v>36<\/x:v>/u);
    for(const part of parts) assert.deepEqual(saved[part],authored[part],part);
    await call('document.discard',{id});
    const reopened=await open();
    check(await preview(reopened,grid),36);
    assert.deepEqual((await preview(reopened,audit)).offlineFormula,{state:'cached',sources:['WEBSERVICE']});
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-94-native-reopened.xlsx'));
  } finally {
    await runtime.close();
    if(prior===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
