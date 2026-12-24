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
import { blank,range,batch,formula,set,read,round } from '../xlsx-function-roundtrip.mjs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { installed, documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { xlsxPart, createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'spill-interop');

const name='xlsx-129-native-blocked-spill.xlsx';
const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const {recalculateXlsxWorkbook}=await xlsxPart('spreadsheet/calculationEditor.js');
const {readOoxmlArchive}=await installed('document/dist/opc/opc/package.js');
const {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute,parseOoxmlXml}=await installed('document/dist/opc/ooxml/xmlAst.js');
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
    saved=session.serialize();
    const parts=readOoxmlArchive(saved);
    inspectSaved(parts,original,manual);
    recalculateXlsxWorkbook(parts);
    inspectSaved(parts,original,manual,true);
  } finally {session.close()}
  const name=manual?'xlsx-129-blocked-spill-manual-reopened.xlsx':'xlsx-129-blocked-spill-native-reopened.xlsx';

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

test('An authored LET or lambda result owns its entire array, including aliases and captures',()=>{
  const filename='lexical-results.xlsx', options={preview:false};
  const s=blank(filename,options);
  try {
    const expression='LET(s,2,MAP(G2:G7,LAMBDA(y,y*s)))';
    const stored='_xlfn.LET(_xlpm.s,2,_xlfn.MAP(G2:G7,_xlfn.LAMBDA(_xlpm.y,_xlpm.y*_xlpm.s)))';
    batch(s,range('G2',[[10],[20],[30],[40],[50],[60]]),
      formula('K14',expression),
      formula('M14','LET(data,SEQUENCE(3),data)'),
      formula('O14','LET(scale,2,LET(series,G2:G4,series*scale))'),
      formula('Q14','LAMBDA(items,items)(G2:G4)'),
      formula('S14','LET(size,3,expandList,LAMBDA(n,SEQUENCE(n)),expandList(size))'),
      formula('U14','LET(items,SEQUENCE(3),SUM(items))'),
      formula('W14','LET(items,SEQUENCE(3),LET(items,5,items))'),
      formula('Y14','LET(value,4,LAMBDA(v,v+1)(value))'));
    const inspect=(doc,first)=>{
      for(const [col,values]of Object.entries({K:[first,40,60,80,100,120],M:[1,2,3],O:[first,40,60],Q:[first/2,20,30],S:[1,2,3]})) {
        const anchor=col+'14';
        assert.equal(read(doc,anchor).formula.kind,'dynamicArray',anchor);
        for(const [i,expected]of values.entries()){
          const ref=col+(14+i), value=read(doc,ref);
          assert.equal(value.value,expected,ref);
          if(i)assert.deepEqual(value.formulaMembership,{kind:'dynamicArray',masterCell:anchor,range:anchor+':'+col+(13+values.length)},ref);
        }
      }
      for(const [ref,expected]of [['U14',6],['W14',5],['Y14',5]]){
        assert.equal(read(doc,ref).formula.kind,'normal',ref);
        assert.equal(read(doc,ref).value,expected,ref);
        assert.equal(read(doc,ref[0]+'15').value,null);
      }
    };
    inspect(s,20);
    const prior=s.state();
    assert.throws(()=>s.apply(set('K19',123)),/spill|溢出|数组/i);
    assert.deepEqual(s.state(),prior);
    s.apply(set('G2',17));inspect(s,34);
    s.undo();inspect(s,20);s.redo();inspect(s,34);
    round(s,filename,options,[['K14',stored,34]],doc=>inspect(doc,34));
  }finally{s.close()}
});

test('A stored scalar keeps its owner until the expression changes and never overwrites a neighbor',()=>{
  const n='lexical-scalar.xlsx',options={preview:false},s=blank(n,options);
  const raw='LET(factor,2,MAP(G2:G4,LAMBDA(k,k*factor)))';
  const stored='_xlfn.LET(_xlpm.factor,2,_xlfn.MAP(G2:G4,_xlfn.LAMBDA(_xlpm.k,_xlpm.k*_xlpm.factor)))';
  let entries;
  try {
    batch(s,range('G2',[[10],[20],[30]]),formula('K14','10*2'),set('K15',555));
    entries=unzipSync(s.serialize());
  } finally {s.close()}
  const xml=strFromU8(entries[worksheetPart]);
  assert.ok(xml.includes('>10*2<'));
  entries[worksheetPart]=strToU8(xml.replace('>10*2<','>'+stored+'<'));
  const bytes=Buffer.from(zipSync(entries)),session=createXlsxDocumentSession(n,bytes,options);
  const scalar=t=>{
    assert.equal(read(t,'K14').formula.text,stored);
    assert.equal(read(t,'K14').formula.kind,'normal');
    assert.equal(read(t,'K14').value,20);
    assert.equal(read(t,'K15').value,555);
    assert.equal(read(t,'K16').value,null);
  };
  try {
    scalar(session);
    session.apply(set('P7',12));
    for (const formulaText of [stored,raw]) {
      session.apply(formula('K14',formulaText));
      scalar(session);
    }
    round(session,n,options,[['K14',stored,20]],scalar);
    session.apply(formula('K14',raw.replace('factor,2','factor,3')));
    assert.equal(read(session,'K14').value,'#SPILL!');
    assert.equal(read(session,'K15').value,555);
    session.undo();scalar(session);session.redo();
    session.apply(set('K15',null));
    assert.deepEqual(['K14','K15','K16'].map(x=>read(session,x).value),[30,60,90]);
    session.undo();
    assert.equal(read(session,'K15').value,555);
    assert.equal(read(session,'K14').value,'#SPILL!');
  }finally{session.close()}
});
