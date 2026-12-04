import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const filename='xlsx-128-worksheet-spelling-selection.xlsx';
const path=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx',filename);
const output=resolve(process.argv[3] ?? 'dist/test-results/xlsx-spelling');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const {readXlsxSpelling}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/ast/spellingView.js')).href);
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
  assert.equal(book.state().legacyFallbackCount,0);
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
