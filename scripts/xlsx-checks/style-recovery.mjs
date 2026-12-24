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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';
const sample = process.env.MOKREW_XLSX_STYLE_SAMPLES;
const sheet='workbook:sheet:1',part='xl/styles.xml',first='xl/worksheets/sheet1.xml';
const mismatch='XLSX_CELL_XFS_COUNT_MISMATCH';
const applyStyle=doc=>doc.apply({kind:'sheet.setRangeStyle',sheetId:sheet,range:'Z42',style:{font:{bold:true,italic:true}}});
const read=(doc,sheetId,cell)=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const issue=doc=>doc.ast().parseDiagnostics.filter(d=>d.code===mismatch);
const styles=bytes=>strFromU8(unzipSync(bytes)[part]);
const image=doc=>[...doc.ast().worksheets.values()].map(s=>{
  assert.ok(!s.opaqueSource,s.partPath);
  const first=s.cells[0]?.reference??'A1';
  read(doc,s.id,first);
  return [s.id,s.cells.filter(c=>s.id!==sheet||c.reference!=='Z42').map(c=>[c.reference,c.styleIndex,
    s.cellPresentations.get(c.reference)?.effectiveStyleIndex,c.formula?.text])];
});

test('I06 overdeclared count does not authorize dangling column, row or cell indices',()=>{
  const doc=blank('invalid.xlsx');
  doc.apply({kind:'sheet.setRange',sheet,startCell:'A1',values:[[1,2],[3,4]]});
  applyStyle(doc);
  const archive=unzipSync(doc.compile({mode:'full'}).bytes);
  doc.close();
  const xml=strFromU8(archive[part]);
  const count=Number(xml.match(/<cellXfs count="(\d+)"/u)[1]);
  const last=count-1;
  archive[part]=strToU8(xml.replace('<cellXfs count="'+count+'"','<cellXfs count="99"'));
  archive[first]=strToU8(strFromU8(archive[first])
    .replace('<sheetData>', '<cols><col min="1" max="1" style="'+last+'"/><col min="2" max="2" style="89"/></cols><sheetData>')
    .replace('<row r="1"','<row r="1" customFormat="1" s="90"').replace('<c r="A1"','<c r="A1" s="91"'));
  const bytes=zipSync(archive);
  const inspect=book=>{
    assert.deepEqual(issue(book).map(x=>[x.declared,x.actual]),[[99,count]]);
    const s=book.ast().worksheets.get(sheet);
    assert.equal(s.columnRanges[1].styleDiagnostic.value,'89');
    assert.equal(s.rows[0].styleDiagnostic.value,'90');
    assert.deepEqual(s.cells[0].styleDiagnostic,{code:'invalid-style-index',value:'91',styleCount:count,fallback:last});
    assert.equal(s.cellPresentations.get('A1').effectiveStyleIndex,last);
    assert.equal(s.cellPresentations.get('B1').effectiveStyleIndex,0);
    assert.equal(read(book,sheet,'B2').value,4);
  };
  const book=open('invalid.xlsx',bytes);
  inspect(book);
  book.apply({kind:'sheet.setCell',sheet,cell:'C9',value:9});
  for(const mode of ['incremental','full']){
    const reopened=open('invalid.xlsx',book.compile({mode}).bytes);
    inspect(reopened);
    reopened.close();
  }
  book.close();
  for(const replacement of [
    xml.replace('<cellXfs count="'+count+'"','<cellXfs count="-1"'),
    xml.replace(/<fonts count="\d+"/u,'<fonts count="999"'),
    xml.replace('</cellXfs>','<font/></cellXfs>'),
  ]) {
    assert.notEqual(replacement,xml);
    const bad=open('invalid.xlsx',zipSync({...archive,[part]:strToU8(replacement)}));
    assert.equal(bad.ast().worksheets.get(sheet).opaqueSource,true);
    assert.equal(issue(bad).length,0);
    bad.close();
  }
});

// Pass the archived External output directory to exercise the 18 originals from 04.
const cases=[
  ['W050','RMT/UI-run-RMT.xlsx','2d31835b9844'],
  ['W051','RMT/pg127.xlsx','ea821289144a'],
  ['W052','RMT/pg128.xlsx','f6de8b1b3cf5'],
  ['W053','RMT/pg128x.xlsx','2369b3cee282'],
  ['W054','RMT/pg129.xlsx','1ecc20a580ec'],
  ['W055','RMT/pg130.xlsx','fa0f682fc8a7'],
  ['W056','RMT/pg131.xlsx','86791ac1046c'],
  ['W057','RMT/pg132.xlsx','bdc31b9b2d28'],
  ['W058','RMT/pg133.xlsx','3f2be2da56d5'],
  ['W059','RMT/pg133new.xlsx','c3f5c6e84b05'],
  ['W060','RMT/pg134again.xlsx','5b0e76f025d4'],
  ['W061','RMT/pg134c.xlsx','97a6a78a14af'],
  ['W062','RMT/pg134two.xlsx','21bb01e048ee'],
  ['W063','RMT/pg135.xlsx','f4e14f474f80'],
  ['W064','RMT/pg136.xlsx','2d31835b9844'],
  ['W065','RMT/t71.xlsx','2b936a6de5c8'],
  ['W066','RMT/t72.xlsx','0b5a79b727a1'],
  ['W094','bookRMO/Test-RMOresults.xlsx','a321f6ccb2ce'],
];
if (sample) for(const [id,path,digest] of cases) test('I06 '+id+' keeps actual xf positions and extensions',()=>{
  const bytes=readFileSync(join(sample,path));
  assert.equal(createHash('sha256').update(bytes).digest('hex').slice(0,12),digest);
  const doc=open(path,bytes);
  const baseline=image(doc);
  const [declared,actual]=id==='W094'?[8,9]:id==='W065'?[5,6]:[6,8];
  assert.deepEqual(issue(doc).map(d=>[d.partPath,d.declared,d.actual]),[[part,declared,actual]]);
  assert.ok(baseline.some(([,cells])=>cells.some(([,index])=>index===actual-1)));
  assert.deepEqual(doc.serialize(),bytes);
  doc.apply({kind:'sheet.setCell',sheet,cell:'Z42',value:'I06-'+id});
  for(const mode of ['incremental','full']){
    const output=doc.compile({mode}).bytes;
    if(mode==='incremental') assert.equal(styles(output),styles(bytes));
    const reopened=open(path,output);
    assert.deepEqual(image(reopened),baseline);
    assert.equal(read(reopened,sheet,'Z42').value,'I06-'+id);
    reopened.close();
  }
  doc.undo();
  assert.deepEqual(doc.serialize(),bytes);
  applyStyle(doc);
  for(const mode of ['incremental','full']){
    const output=doc.compile({mode}).bytes;
    const xml=styles(output);
    const count=Number(xml.match(/<cellXfs count="(\d+)"/u)[1]);
    assert.equal(count,xml.match(/<cellXfs\b.*?<\/cellXfs>/su)[0].match(/<xf\b/gu).length);
    assert.ok(count>=actual);
    assert.match(xml,/<x14:slicerStyles\b[^>]*defaultSlicerStyle="SlicerStyleLight1"/u);
    const reopened=open(path,output);
    assert.equal(issue(reopened).length,0);
    assert.deepEqual(image(reopened),baseline);
    reopened.close();
  }
  doc.close();
});
