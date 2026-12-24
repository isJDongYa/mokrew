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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const filename='xlsx-128-worksheet-spelling-selection.xlsx';
const path=resolve(process.argv[2] ?? resolve(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1', '__echoink_document_fixtures__/xlsx'),filename);
const output=resolve(process.argv[3] ?? 'dist/test-results/xlsx-spelling');
const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const {readXlsxSpelling}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/ast/spellingView.js')).href);
const {spellingRichValue}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-spelling-runs.js')).href);
const original=readFileSync(path);
const workbook=(bytes=original)=>createXlsxDocumentSession(path,bytes);
const id='workbook:sheet:1';
const raw=(value,ref)=>value.ast().worksheets.get(id).cells.find(cell=>cell.reference===ref);
const spelling=(value,ranges)=>value.readWorkbookView({view:'selection-spelling',sheet:id,ranges});
const target='Check teh route marker.';
const correction='Check the route marker.';
const rich='Inspect teh berth.';

test('XLSX-E107 projects only editable/plain sourcetext in the selected native range',()=>{
  const book=workbook();
  assert.deepEqual(spelling(book,['B4:B8','B4']).cells,[
    {cell:'B4',text:target,writable:true},{cell:'B5',text:'Please recieve the permit.',writable:true},
  ]);
  assert.deepEqual(spelling(book,['C4']).cells,[{cell:'C4',text:target,writable:true}]);
  assert.equal(raw(book,'B6').formula.text,'"Please recieve the permit."');
  assert.equal(raw(book,'B7').content.value.kind,'rich');
  assert.equal(raw(book,'B8').content.value,42);
  book.apply({kind:'sheet.setProtection',sheetId:id,protection:{sheet:true}});
  assert.deepEqual(spelling(book,['B4']).cells,[{cell:'B4',text:target,writable:false}]);
  const cells=Array.from({length:182},(_,index)=>({reference:`A${index+1}`,row:index+1,column:1,
    content:{kind:'inlineString',value:{kind:'plain',text:'selected word '+index}}}));
  const large={worksheets:new Map([[id,{cells}]])};
  const first=readXlsxSpelling(large,{sheet:id,ranges:['A1:A182']});
  const second=readXlsxSpelling(large,{sheet:id,ranges:['A1:A182'],after:first.next});
  assert.deepEqual([first.cells.length,second.cells.length,second.next],[180,2,undefined]);
  assert.deepEqual([...first.cells,...second.cells].map(item=>item.cell),cells.map(cell=>cell.reference));
});

test('XLSX-E107 native spelling correction isolates a shared string alias and preserves formula/rich source on reopen',async()=>{
  const book=workbook();
  const [picked]=spelling(book,['B4:B8']).cells;
  assert.equal(picked.text,target);
  const style=book=>book.ast().worksheets.get(id).cellPresentations.get('B4').effectiveStyleIndex;
  const prior=style(book);
  assert.ok(prior>0);
  book.apply({kind:'sheet.setTypedCell',sheetId:id,cell:picked.cell,content:{kind:'inlineString',value:{kind:'plain',text:correction}}});
  const saved=book.save();
  const reopened=workbook(saved);
  assert.equal(style(reopened),prior);
  assert.equal(raw(reopened,'B4').content.value.text,correction);
  assert.equal(raw(reopened,'C4').content.kind,'sharedString');
  assert.equal(reopened.ast().sharedStrings[raw(reopened,'C4').content.index].text,target);
  assert.equal(raw(reopened,'B6').formula.text,'"Please recieve the permit."');
  const format=raw(reopened,'B7').content.value;
  assert.equal(format.kind,'rich');
  assert.equal(format.text,rich);
  assert.equal(format.runs[0].properties.bold,true);
  const originalZip=unzipSync(original);
  const savedZip=unzipSync(saved);
  const worksheet='xl/worksheets/sheet1.xml';
  const richSource=/<x:c r="B7"[^>]*>[\s\S]+?<\/x:c>/u;
  assert.equal(Buffer.from(savedZip[worksheet]).toString().match(richSource)[0],Buffer.from(originalZip[worksheet]).toString().match(richSource)[0]);
  assert.deepEqual(savedZip['xl/worksheets/sheet2.xml'],originalZip['xl/worksheets/sheet2.xml']);
  const schema=await reopened.validateSchema({part:worksheet});
  assert.deepEqual([schema.checkedParts,schema.invalidParts],[1,0],JSON.stringify(schema.issues));
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx128-native-spelling-reopened.xlsx'),saved);
});

const richPage=(book,ranges)=>book.readWorkbookView({view:'selection-spelling',sheet:id,ranges,richText:true});
function correct(book,item,edits){
  assert.ok(item.writable);
  const value=spellingRichValue(item.runs,edits);
  book.apply({kind:'sheet.setTypedCell',sheetId:id,cell:item.cell,content:{kind:'inlineString',value}});
}
test('U-H02 native spelling keeps formatting boundaries when the selected word crosses two runs',async()=>{
  const book=workbook();
  try{
    const items=richPage(book,['B4:B8']).cells;
    assert.deepEqual(items.map(x=>x.cell),['B4','B5','B7']);
    const item=items[2];
    assert.deepEqual(item.runs,[{text:'Inspect te',properties:{bold:true}},{text:'h berth.'}]);
    correct(book,item,[{start:8,word:'teh',replacement:'the'}]);
    const expected=[{text:'Inspect th',properties:{bold:true}},{text:'e berth.'}];
    assert.deepEqual(richPage(book,['B7']).cells[0].runs,expected);
    assert.ok(book.undo());assert.deepEqual(richPage(book,['B7']).cells[0],item);
    assert.ok(book.redo());
    for(const mode of ['full','incremental']){
      const copy=workbook(book.compile({mode}).bytes);
      try{
        assert.deepEqual(richPage(copy,['B7']).cells[0],{...item,text:'Inspect the berth.',runs:expected});
        assert.equal(raw(copy,'B6').formula.text,'"Please recieve the permit."');
        assert.equal(raw(copy,'B8').content.value,42);
        const schema=await copy.validateSchema({part:'xl/worksheets/sheet1.xml'});
        assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
      }finally{copy.close()}
    }
    book.apply({kind:'sheet.setProtection',sheetId:id,protection:{sheet:true}});
    assert.equal(richPage(book,['B7']).cells[0].writable,false);
  }finally{book.close()}
});

test('U-H02 batched replacements use original offsets, preserve rich shared-string aliases and isolate their properties',()=>{
  const parts=unzipSync(original);
  const shared='xl/sharedStrings.xml';
  parts[shared]=strToU8(strFromU8(parts[shared]).replace('<t>Check teh route marker.</t>',
    '<r><rPr><b/><color rgb="FF336699"/></rPr><t>🌕 misp</t></r>'+
    '<r><rPr><i/></rPr><t>ell and te</t></r><r><rPr><u/></rPr><t>h.</t></r>'));
  const book=workbook(zipSync(parts));
  try{
    const [a,b]=richPage(book,['B4:C4']).cells;
    assert.equal(a.text,'🌕 mispell and teh.');
    const edits=[{start:a.text.indexOf('teh'),word:'teh',replacement:'the'},
      {start:a.text.indexOf('mispell'),word:'mispell',replacement:'misspell'}];
    assert.throws(()=>spellingRichValue(a.runs,[edits[1],edits[1]]),/拼写/u);
    assert.throws(()=>spellingRichValue(a.runs,[{...edits[0],start:0}]),/拼写/u);
    correct(book,a,edits);
    const copy=workbook(book.save());
    try{
      const [first,alias]=richPage(copy,['B4:C4']).cells;
      assert.deepEqual(alias,b);
      assert.equal(raw(copy,'C4').content.kind,'sharedString');
      assert.equal(raw(copy,'B4').content.kind,'inlineString');
      assert.equal(first.text,'🌕 misspell and the.');
      assert.deepEqual(first.runs.map(r=>r.text),['🌕 miss','pell and th','e.']);
      assert.deepEqual(first.runs.map(r=>r.properties),a.runs.map(r=>r.properties));
    }finally{copy.close()}
  }finally{book.close()}
});

test('U-H02 spelling omits phonetic data, mismatched text, stale metadata and unsupported formatting',()=>{
  const base={kind:'rich',text:'teh',runs:[{text:'teh',properties:{bold:true}}]};
  const cells=[{...base,phoneticRuns:[{start:0,end:3,text:'reading'}]},{...base,phoneticProperties:{fontId:1}},
    {...base,text:'different'},{...base,runs:[{text:'teh',properties:{sizeHint:1}}]},
    {...base,runs:[{text:'teh',properties:{bold:'yes'}}]},base,base]
    .map((value,i)=>({reference:'A'+(i+1),row:i+1,column:1,...(i===5?{metadata:{}}:{}),content:{kind:'inlineString',value}}));
  const result=readXlsxSpelling({worksheets:new Map([[id,{cells}]])},{sheet:id,ranges:['A1:A7'],richText:true});
  assert.deepEqual(result.cells.map(c=>c.cell),['A7']);
});
