import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-compatibility-lexicals');
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const preserved=['xl/calendar-order.xml','xl/workbook.xml','xl/calibration-connections.xml','xl/pivotTables/compact-layout.xml'];
const edit={kind:'sheet.setPrintSettings',sheetId:'workbook:sheet:1',printOptions:{gridLines:true}};
const inspection={view:'workbook-package',section:'compatibility-lexicals'};
const view={view:'grid',sheet:'workbook:sheet:1',rowStart:3,rowCount:1,columnStart:1,columnCount:3};
const strictIso=['1900-02-28T00:00:00','1900-03-01T00:00:00','1900-03-01T12:00:00'];
// Style 13 uses numFmtId 203 (yyyy-mm-dd hh:mm) in both sample files.
const dateOutput={
  strict:['1900-02-28 00:00','1900-03-01 00:00','1900-03-01 12:00'],
  transitional:['1900-02-28 00:00','1900-02-29 00:00','1900-03-01 12:00'],
};
const details=item=>Object.fromEntries(item.details.map(pair=>[pair.key,pair.value]));

function verify(report,family) {
  const strict=family==='strict';
  const records=report.rows;
  const get=(kind,term)=>records.find(item=>item.kind===kind&&(!term||JSON.stringify(item).includes(term)));
  const cells=records.filter(item=>item.kind==='date-storage'&&item.sheet==='Formula checks');
  assert.deepEqual(cells.map(item=>[item.reference,details(item).t,details(item).v,details(item).display]),[
    ['A3',strict?'d':'n',strict?strictIso[0]:'59',dateOutput[family][0]],
    ['B3',strict?'d':'n',strict?strictIso[1]:'60',dateOutput[family][1]],
    ['C3',strict?'d':'n',strict?strictIso[2]:'61.5',dateOutput[family][2]],
  ]);
  assert.equal(details(cells[1])['logical type'],strict?'isoDate':'excel1900LeapDay');
  assert.equal(details(cells[2])['date system'],'1900');
  for (const reference of ['D5','D6']) {
    const row=get('calculation-reference',reference);
    assert.equal(row.part,'xl/calendar-order.xml');
    assert.equal(details(row)[strict?'r':'ref'],reference);
    assert.equal(details(row)[strict?'ref':'r'],undefined);
  }
  assert.equal(details(get('calculation-reference','D5')).l,'true');
  assert.equal(details(get('calculation-reference','D6')).s,'true');
  const file=details(get('file-sharing'));
  assert.equal(file.readOnlyRecommended,'true');
  assert.equal(file.userName,'Survey archive');
  assert.equal(file.reservationPassword,strict?undefined:'legacy verifier');
  const filter=get('dynamic-filter');
  assert.equal(filter.reference,'A3:C4');
  assert.equal(details(filter).colId,'1');
  assert.equal(details(filter).showButton,'false');
  assert.equal(details(filter).hiddenButton,'true');
  assert.equal(details(filter)[strict?'maxValIso':'maxVal'],strict?'2026-02-19T00:00:00':'46072');
  assert.equal(details(filter)[strict?'maxVal':'maxValIso'],undefined);
  const pivot=get('pivot-area',strict?'topEnd':'topRight');
  assert.equal(pivot.part,'xl/pivotTables/compact-layout.xml');
  assert.equal(details(pivot).axis,'axisRow');
  const text=get('text-source');
  assert.equal(text.title,'Paper survey export');
  assert.equal(text.part,'xl/calibration-connections.xml');
  const params=details(text);
  const actual=[params.codePage,params.characterSet,params.fileType,params.qualifier,params.delimiter,params.firstRow,params['textField 2']];
  assert.deepEqual(actual,[strict?undefined:'936','GBK','dos','singleQuote','|','4','DMY · 2']);
}

test('XLSX P279–P283/P285/P286 schema-valid Strict and Transitional lexical semantics plus AST save/reopen',async()=>{
  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx90-')));
  const previous=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  try {
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Calendar compatibility survey'});
    const call=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    for (const family of ['strict','transitional']) {
      const name='xlsx-90-'+family+'-calendar-lexicals.xlsx';
      const original=readFileSync(join(fixtures,name));
      const native=createXlsxDocumentSession(name,original);
      try {
        const result=await native.validateSchema({});
        assert.equal(result.family,family);
        assert.equal(result.invalidParts,0,JSON.stringify(result.issues));
        verify(native.inspectPackage(inspection),family);
        const dates=['A3','B3','C3'].map(cell=>native.readWorkbookView({view:'xlsx-agent-ast',
          selector:{scope:'cell',sheetId:edit.sheetId,cell}}).xlsx.cell);
        assert.deepEqual(dates.map(cell=>cell.value),family==='strict'?strictIso:[59,60,61.5]);
        assert.deepEqual(dates.map(cell=>cell.formattedValue),dateOutput[family]);
        const receipt=native.apply(edit);
        assert.ok(receipt.changedNodeIds[0].endsWith(':print'));
        assert.equal(native.state().legacyFallbackCount,0);
      } finally { native.close() }

      const path=join(root,name);
      copyFileSync(join(fixtures,name),path);
      const open=async()=>(await call('document.open',{path})).id;
      const preview=async(id,request)=>(await call('document.preview',{id,...request})).content;
      const id=await open();
      verify(await preview(id,inspection),family);
      assert.deepEqual((await preview(id,view)).rows[0].cells.map(cell=>cell.value),dateOutput[family]);
      await call('document.mode',{id,edit:true});
      await call('document.command',{id,command:edit});
      await call('document.save',{id});
      const before=unzipSync(original);
      const after=unzipSync(readFileSync(path));
      for (const part of preserved) assert.deepEqual(after[part],before[part],part);
      const worksheet=new TextDecoder().decode(after['xl/worksheets/sheet1.xml']);
      assert.match(worksheet,/<x:printOptions gridLines="1"\/>/u);
      assert.match(worksheet,family==='strict'?/maxValIso="2026-02-19T00:00:00"/u:/maxVal="46072"/u);
      await call('document.discard',{id});
      const reopened=await open();
      verify(await preview(reopened,inspection),family);
      assert.deepEqual((await preview(reopened,view)).rows[0].cells.map(cell=>cell.value),dateOutput[family]);
      const result=await preview(reopened,{view:'workbook-schema-validation'});
      assert.equal(result.family,family);
      assert.equal(result.invalidParts,0,JSON.stringify(result.issues));
      await call('document.discard',{id:reopened});
      mkdirSync(output,{recursive:true});
      copyFileSync(path,join(output,'xlsx-90-native-'+family+'-reopened.xlsx'));
    }
  } finally {
    await runtime.close();
    if (previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
