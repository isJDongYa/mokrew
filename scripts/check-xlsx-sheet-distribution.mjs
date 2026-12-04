import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-sheet-distribution');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const name='xlsx-101-harbor-linked-intake.xlsx';
const responses='xlsx-101-authorized-form-responses.xlsx';
const sheet='workbook:sheet:1';
const notes='workbook:sheet:2';
const part='xl/surveys/soundings-intake.xml';
const list={view:'surveyIntake',sheet};
const share={view:'shareRange',sheet:notes,range:'B3:C5'};
const base64=readFileSync(join(fixtures,responses)).toString('base64');
const intake={...list,part,base64};
const apply={...intake,action:'import-plan',responses:['102','104']};
const unchanged=[part,'xl/station-connections.xml','xl/cached-query.xml','xl/worksheets/sheet2.xml'];
const source=readFileSync(join(fixtures,name));
const values = result=>result.rows.map(row=>row.cells.map(cell=>cell.value));

function verifyProjection(result,range='A4:B8') {
  assert.deepEqual([result.source.part,result.source.title,result.source.table,result.source.range],
    [part,'Soundings intake form','SoundingsReadings',range]);
  assert.deepEqual(result.source.fields,[
    {index:0,label:'Identify your station',target:'Station',required:true},
    {index:1,label:'Record north water level',target:'North gate',required:true},
  ]);
  assert.deepEqual(result.responses,[
    {id:'101',answers:['West spillway','22.5'],missing:[]},
    {id:'102',answers:['South gate','12.75'],missing:[]},
    {id:'103',answers:['Pier needs follow-up',''],missing:['Record north water level']},
    {id:'104',answers:['North canal','17.25'],missing:[]},
  ]);
}
const gridRequest=(rowStart,rowCount,columnCount)=>({view:'grid',sheet,rowStart,rowCount,columnStart:1,columnCount});

test('XLSX E269–E273/E278 authorized response intake and permission-aware native range sharing',async()=>{
  const direct=createXlsxDocumentSession(name,source);
  let standalone;
  try {
    verifyProjection(direct.readWorkbookView({...intake,action:'responses'}));
    assert.throws(()=>direct.readWorkbookView({...apply,responses:['103']}),/incomplete/u);
    assert.throws(()=>direct.readWorkbookView({...apply,part:'xl/other-survey.xml'}),/registered/u);
    assert.throws(()=>direct.readWorkbookView({...intake,action:'responses',base64:source.toString('base64')}),/does not match/u);
    const {commands}=direct.readWorkbookView(apply);
    assert.deepEqual(commands.map(({destination,values})=>[destination,values]),[
      ['A9',['South gate','12.75']],['A10',['North canal','17.25']],
    ]);
    const revision=direct.apply({kind:'document.batch',commands});
    assert.ok(revision.changed);
    assert.equal(direct.state().legacyFallbackCount,0);
    assert.ok(direct.undo());
    assert.ok(direct.redo());
    assert.deepEqual(values(direct.readWorkbookView(gridRequest(9,2,2))),[['South gate',12.75],['North canal',17.25]]);
    const permission=direct.readWorkbookView(share);
    assert.deepEqual(permission.permissions,[{name:'Survey supervisors',ranges:['B4:C4'],verifier:undefined,descriptors:0}]);
    assert.equal(permission.protectedSheet,true);
    assert.equal(direct.readWorkbookView({...share,range:'A1:Z30'}).exportable,false);
    standalone=direct.readWorkbookView({...share,action:'export'});
    const formulaCopy=direct.readWorkbookView({view:'shareRange',sheet,range:'B5:D5',action:'export'});
    const decoded=new TextDecoder().decode(unzipSync(Buffer.from(formulaCopy.base64,'base64'))['xl/worksheets/sheet1.xml']);
    assert.doesNotMatch(decoded,/<f[ >]/u);
    assert.match(decoded,/<c r="C1"[^>]*><v>32<\/v>/u);
  } finally {direct.close()}

  const exported=Buffer.from(standalone.base64,'base64');
  const isolated=createXlsxDocumentSession(standalone.name,exported);
  try {
    assert.equal(standalone.name,'Field Notes-B3-C5.xlsx');
    assert.equal(isolated.ast().workbook.sheets.length,1);
    assert.equal(isolated.ast().workbook.sheets[0].name,'Field Notes');
    assert.equal(isolated.ast().worksheets.get(sheet).columnRanges[0].width,35);
    assert.ok(isolated.ast().worksheets.get(sheet).cells.find(cell=>cell.reference==='A1').styleIndex>0);
    assert.deepEqual(values(isolated.readWorkbookView(gridRequest(1,3,2))),[
      ['Observation','Status'],['North gate calibration complete','Reviewed'],['South gate sensor stable','Reviewed'],
    ]);
    assert.equal((await isolated.validateSchema({})).invalidParts,0);
    assert.ok(!Object.keys(unzipSync(exported)).some(name=>name.includes('surveys')||name.includes('connections')||name.includes('embedding')));
  } finally {isolated.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx101-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,name);
  copyFileSync(join(fixtures,name),path);
  try {
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Authorized fields'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,request)=>(await dispatch('document.preview',{id,...request})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    const {commands}=await preview(id,apply);
    await dispatch('document.command',{id,command:{kind:'document.batch',commands}});
    await dispatch('document.save',{id});
    const initial=unzipSync(source);
    const saved=unzipSync(readFileSync(path));
    for(const key of unchanged) assert.deepEqual(saved[key],initial[key],key);
    assert.match(new TextDecoder().decode(saved['xl/tables/soundings.xml']),/ref="A4:B10"/u);
    await dispatch('document.discard',{id});
    const reopened=await open();
    verifyProjection(await preview(reopened,{...intake,action:'responses'}),'A4:B10');
    assert.deepEqual(values(await preview(reopened,gridRequest(9,2,2))),[['South gate','12.75'],['North canal','17.25']]);

    const typed=createXlsxDocumentSession(name,readFileSync(path));
    try {
      assert.deepEqual(typed.ast().worksheets.get(sheet).cells.filter(cell=>['B9','B10'].includes(cell.reference))
        .map(cell=>[cell.reference,cell.content.kind,cell.content.value]),[['B9','number',12.75],['B10','number',17.25]]);
    } finally {typed.close()}

    const {rows}=await preview(reopened,{view:'workbook-package',section:'data-sources'});
    assert.deepEqual(rows.find(row=>row.kind==='query').refresh,{onLoad:false,background:false,disabled:true});
    assert.deepEqual(rows.find(row=>row.kind==='connection').refresh,{onLoad:false,background:false,disabled:false});
    assert.deepEqual(Buffer.from((await preview(reopened,{...share,action:'export'})).base64,'base64'),exported);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-101-native-intake-reopened.xlsx'));
    writeFileSync(join(output,'xlsx-101-native-shared-range.xlsx'),exported);
  } finally {
    await runtime.close();
    if(prior===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
