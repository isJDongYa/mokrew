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
const checkFiles = documentCheck('xlsx', 'sheet-distribution');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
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

  await withDocumentWorkspace(checkFiles.output, 'Authorized fields', async (root, dispatch) => {
    const path=join(root,name);
    copyFileSync(join(fixtures,name),path);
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
  });
});
