import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const name='xlsx-129-native-blocked-spill.xlsx';
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-129-spill-interop');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const importFrom=(module)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const {createXlsxDocumentSession}=await importFrom('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const {recalculateXlsxWorkbook}=await importFrom('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/calculationEditor.js');
const {readOoxmlArchive}=await importFrom('document/dist/opc/opc/package.js');
const {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute,parseOoxmlXml}=await importFrom('document/dist/opc/ooxml/xmlAst.js');
const fixture=join(fixtures,name);
const sheet='workbook:sheet:1';
const worksheetPart='xl/worksheets/sheet1.xml';
const workbookPart='xl/workbook.xml';
const metadataPart='xl/metadata.xml';
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const get=(session,cell)=>{
  const value=session.ast().worksheets.get(sheet).cells.find(value=>value.reference===cell)?.content;
  return value?.kind==='number'?{kind:'number',value:value.value}:value;
};
const xmlText=element=>element?.children.map(node=>node.value??'').join('');
const dom=(entries,part)=>parseOoxmlXml(new TextDecoder().decode(entries.get(part)),part).children.find(child=>child.kind==='element');
const attr=(elt,n)=>getOoxmlAttribute(elt,undefined,n);
const kids=(elt,n)=>childOoxmlElements(elt,ns,n);
const first=(elt,n)=>firstOoxmlElement(elt,ns,n);
const error={kind:'error',code:'#SPILL!'};
const numeric=value=>({kind:'number',value});
const setCell=(session,cell,value)=>session.apply({kind:'sheet.setCell',sheet,cell,value});

function inspectSaved(entries,original,manual,rebuiltChain=false) {
  const worksheet=dom(entries,worksheetPart);
  const cells=new Map(kids(first(worksheet,'sheetData'),'row').flatMap(row=>kids(row,'c')).map(cell=>[attr(cell,'r'),cell]));
  const anchor=cells.get('E10');
  const dependent=cells.get('G10');
  assert.equal(attr(anchor,'cm'),'1');
  assert.equal(attr(first(anchor,'f'),'ref'),'E10');
  assert.equal(attr(first(anchor,'f'),'t'),'array');
  assert.equal(xmlText(first(anchor,'f')),'IF(D10=1,50,{50;60;70})');
  assert.equal(xmlText(first(dependent,'f')),'E10');
  for(const target of [anchor,dependent]) {
    assert.equal(attr(target,'t'),undefined);
    assert.equal(first(target,'v'),undefined);
  }
  assert.equal(xmlText(first(cells.get('H10'),'v')),'6');
  assert.equal(xmlText(first(cells.get('I10'),'v')),'7');
  assert.equal(attr(cells.get('I11'),'t'),'s');
  const rewritten=new Set([workbookPart,worksheetPart]);
  if(rebuiltChain) {
    rewritten.add('[Content_Types].xml');
    rewritten.add('xl/_rels/workbook.xml.rels');
    assert.ok(entries.has('xl/calcChain.xml'));
  }
  for(const [part,bytes] of original) if(!rewritten.has(part)) assert.deepEqual(entries.get(part),bytes,part);
  const calc=first(dom(entries,workbookPart),'calcPr');
  for(const [name,value] of Object.entries({fullCalcOnLoad:'1',forceFullCalc:'1',calcCompleted:'0'})) assert.equal(attr(calc,name),value);
  assert.equal(attr(calc,'calcMode'),manual?'manual':undefined);
}

for(const manual of [false,true]) test('XLSX native blocked dynamic cache, '+(manual?'manual':'automatic')+' mode',async()=>{
  const source=readFileSync(fixture);
  const original=readOoxmlArchive(source);
  const session=createXlsxDocumentSession(fixture,source);
  let saved;
  try {
    assert.deepEqual(get(session,'E10'),numeric(50));
    if(manual) assert.equal(session.apply({kind:'workbook.setCalculation',mode:'manual'}).changed,true);
    assert.equal(setCell(session,'D10',3).changed,true);
    if(manual){
      assert.deepEqual(get(session,'E10'),numeric(50));
      assert.equal(session.apply({kind:'workbook.recalculate'}).changed,true);
    }
    assert.deepEqual(get(session,'E10'),error);
    assert.deepEqual(get(session,'G10'),error);
    assert.deepEqual(get(session,'H10'),numeric(6));
    assert.equal(session.state().legacyFallbackCount,0);
    saved=session.serialize();
    const parts=readOoxmlArchive(saved);
    inspectSaved(parts,original,manual);
    recalculateXlsxWorkbook(parts);
    inspectSaved(parts,original,manual,true);
  } finally {session.close()}
  const name=manual?'xlsx-129-blocked-spill-manual-reopened.xlsx':'xlsx-129-blocked-spill-native-reopened.xlsx';
  mkdirSync(output,{recursive:true});
  const path=join(output,name);
  writeFileSync(path,saved);
  const reopened=createXlsxDocumentSession(path,readFileSync(path));
  try {
    assert.equal(reopened.state().dirty,false);
    assert.deepEqual(reopened.serialize(),saved);
    assert.equal(reopened.ast().workbook.calculation.mode,manual?'manual':'auto');
    assert.deepEqual(get(reopened,'E10'),error);
    assert.deepEqual(get(reopened,'G10'),error);
    assert.equal(reopened.readWorkbookView({view:'spillBlockers',sheet,anchor:'E10'}).cells[0],'E11');
    const schema=await reopened.validateSchema({});
    assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
    assert.equal(setCell(reopened,'E11',null).changed,true);
    if(manual) assert.equal(reopened.apply({kind:'workbook.recalculate'}).changed,true);
    for(const [ref,value] of Object.entries({E10:50,E11:60,E12:70,G10:50,H10:6,I10:7})) assert.deepEqual(get(reopened,ref),numeric(value),ref);
    const healed=readOoxmlArchive(reopened.serialize());
    assert.deepEqual(healed.get(metadataPart),original.get(metadataPart));
    assert.match(new TextDecoder().decode(healed.get(worksheetPart)),/ref="E10:E12">IF\(D10=1,50,\{50;60;70\}\)<\/f><v>50<\/v>/u);
  } finally {reopened.close()}
});
