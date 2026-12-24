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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { xlsxFutureFunctionCases as cases } from './xlsx-future-function-cases.mjs';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-future-functions');
const pathURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(pathURL('tree/dist/startup.js'));
const native='growth.document.xlsx/dist/engine/xlsxRuntime/';
const {createXlsxDocumentSession}=await import(pathURL(native+'session.js'));
const {calculateXlsxWorkbook}=await import(pathURL(native+'spreadsheet/formulaCalculation.js'));
const {xlsxFutureFunctionCatalog}=await import(pathURL(native+'spreadsheet/futureFunctionCatalog.js'));
const {parseXlsxFormula}=await import(pathURL('document/dist/xlsx/formula-language.js'));
const {parseOoxmlXml,findOoxmlElements,firstOoxmlElement,getOoxmlAttribute}=await import(pathURL('document/dist/opc/ooxml/xmlAst.js'));
const name='xlsx-99-future-functions.xlsx';
const sheetId='workbook:sheet:1';
const request={view:'workbook-package',section:'extensions'};
const namespace='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const source=readFileSync(join(fixtures,name));
const rect={view:'grid',sheet:sheetId,rowStart:5,rowCount:159,columnStart:4,columnCount:1};
const hasNoResult=value=>['#NAME?','#BLOCKED!'].includes(value);
const key=(reference,token)=>reference+'!'+token;

function matchValue(actual,expected,label) {
  if(typeof expected==='number') assert.ok(typeof actual==='number' && Math.abs(actual-expected)<=1e-6,label+': '+actual);
  else assert.equal(actual,expected,label);
}
function savedWorksheet(bytes) {
  const xml=new TextDecoder().decode(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  const parsed=parseOoxmlXml(xml);
  return new Map(findOoxmlElements(parsed,namespace,'c').map(cell=>[getOoxmlAttribute(cell,'','r'),cell]));
}
const readText=node=>node?.children.filter(child=>child.kind==='text'||child.kind==='cdata').map(child=>child.value).join('');
function verifySavedFormulas(bytes) {
  const cells=savedWorksheet(bytes);
  for(const [index,[token,formula,result]] of cases.entries()) {
    const ref='D'+(index+5);
    const cell=cells.get(ref);
    assert.equal(readText(firstOoxmlElement(cell,namespace,'f')),formula,token);
    const lexical=readText(firstOoxmlElement(cell,namespace,'v'));
    const actual=getOoxmlAttribute(cell,'','t')==='b'?lexical==='1':
      typeof result==='number'?Number(lexical):lexical;
    if(hasNoResult(result)) assert.equal(lexical,'-444',token);
    else matchValue(actual,result,token);
  }
}
async function inventory(preview) {
  const byCell=new Map();
  for(let offset=0;;offset+=40) {
    const page=await preview({...request,offset});
    for(const row of page.rows) byCell.set(key(row.reference,row.title),row);
    if(offset+page.rows.length>=page.total) break;
  }
  for(const [index,[token,,expected]] of cases.entries()) {
    const row=byCell.get(key('D'+(index+5),token));
    assert.ok(row,token);
    assert.equal(row.functionSupport,hasNoResult(expected)?'preserve-only':'recalculate',token);
    assert.equal(row.functionVersion,xlsxFutureFunctionCatalog.get(token.toUpperCase()).version,token);
  }
  return byCell;
}

test('XLSX V385 and V386 check all official future-function spellings and runtime evidence through native save and reopen',async()=>{
  assert.equal(cases.length,159);
  assert.equal(xlsxFutureFunctionCatalog.size,159);
  const unpublished = [...xlsxFutureFunctionCatalog].filter(([, entry]) => entry.version === '').map(([token]) => token);
  assert.deepEqual(unpublished.sort(), [
    'ECMA.CEILING', '_XLFN.PQSOURCE', '_XLFN.PYTHON_STR', '_XLFN.PYTHON_TYPE', '_XLFN.PYTHON_TYPENAME', '_XLFN.QUERYSTRING',
  ]);
  assert.equal(xlsxFutureFunctionCatalog.size - unpublished.length, 153);
  assert.equal(xlsxFutureFunctionCatalog.get('_XLFN.SWITCH').version, '2016 / 2019');
  assert.deepEqual(parseXlsxFormula('SUBSTITUTE("a,b",",",";")').arguments.map(item=>item.value),['a,b',',',';']);
  assert.equal(parseXlsxFormula('LEN(")")').arguments[0].value,')');
  const evaluation=calculateXlsxWorkbook(source,{random:()=>0.5});
  for(const [index,[token,,result]] of cases.entries()) {
    const actual=evaluation.value(sheetId,'D'+(index+5));
    matchValue(actual.kind==='error'?actual.code:actual.value,result,token);
  }
  assert.equal(cases.filter(row=>!hasNoResult(row[2])).length,152);
  assert.equal(cases.filter(row=>hasNoResult(row[2])).length,7);
  const direct=createXlsxDocumentSession(name,source);
  try {
    await inventory(request=>direct.inspectPackage(request));
    assert.ok(direct.apply({kind:'workbook.recalculate'}).changed);
    verifySavedFormulas(direct.save());
  } finally {direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx99-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,name);
  copyFileSync(join(fixtures,name),path);
  try {
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Future functions inventory'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,request)=>(await dispatch('document.preview',{id,...request})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    // Automatic calculation on open updates the AST but keeps the source
    // package intact until the author edits the workbook.
    const ast=selector=>preview(id,{view:'xlsx-agent-ast',selector:{sheetId,...selector}});
    const trace=async()=> (await ast({scope:'calculation',cell:'D5'})).xlsx;
    const initial=await dispatch('document.status',{id});
    assert.equal((await ast({scope:'cell',cell:'D5'})).xlsx.cell.value,4);
    const previous=await trace();
    await dispatch('document.command',{id,command:{kind:'workbook.recalculate'}});
    const receipt=await trace();
    assert.ok(receipt.evaluationEpoch>previous.evaluationEpoch);
    assert.equal(receipt.execution,'evaluated');
    assert.equal(receipt.reason,'explicit');
    const unchanged=await dispatch('document.status',{id});
    assert.equal(unchanged.dirty,false);
    assert.equal(unchanged.revision,initial.revision);
    await dispatch('document.save',{id});
    assert.deepEqual(readFileSync(path),source);
    const marker=async()=> (await ast({scope:'cell',cell:'J3'})).xlsx.cell;
    assert.equal((await marker()).present,false);
    await dispatch('document.command',{id,command:{kind:'sheet.setCell',sheet:sheetId,cell:'J3',value:37}});
    assert.equal((await marker()).value,37);
    await dispatch('document.command',{id,direction:'undo'});
    assert.equal((await marker()).present,false);
    await dispatch('document.command',{id,direction:'redo'});
    assert.equal((await marker()).value,37);
    await dispatch('document.save',{id});
    verifySavedFormulas(readFileSync(path));
    await dispatch('document.discard',{id});
    const reopened=await open();
    assert.equal((await preview(reopened,{view:'xlsx-agent-ast',selector:{scope:'cell',cell:'J3',sheetId}})).xlsx.cell.value,37);
    await inventory(request=>preview(reopened,request));
    const grid=await preview(reopened,rect);
    assert.equal(grid.rows.length,159);
    assert.deepEqual(grid.rows.slice(0,3).map(row=>row.cells[0].value),['4','-444','1']);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-99-native-reopened.xlsx'));
  } finally {
    await runtime.close();
    if(prior===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});
