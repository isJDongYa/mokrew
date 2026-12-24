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
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {unzipSync} from 'fflate';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3] ?? 'dist/test-results/xlsx-worksheet-transfer');
const {createXlsxDocumentSession}=await import(pathToFileURL(resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree',
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const origin=join(fixtures,'xlsx-104-worksheet-copy-source.xlsx');
const destination=join(fixtures,'xlsx-104-worksheet-copy-target.xlsx');
const source=()=>createXlsxDocumentSession(origin,readFileSync(origin));
const target=(bytes=readFileSync(destination))=>createXlsxDocumentSession(destination,bytes);
const transfer=(source,sheet='workbook:sheet:1')=>source.readWorkbookView({view:'sheet-copy-package',sheet});
const imported='workbook:sheet:3';
const workbench=(session)=>session.readWorkbookView({view:'workbench'}).workbook;
const grid=(session,sheet)=>Object.fromEntries(session.readWorkbookView({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:15,columnCount:12})
  .rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));

function checkReopened(book){
  const wb=workbench(book);
  assert.deepEqual(wb.sheets.map(x=>x.name),['Local readings','Existing totals','Local readings (2)']);
  const latest=wb.sheets[2];
  assert.equal(latest.tables[0].name,'OutletReadings_2');
  assert.equal(wb.sheets[0].tables[0].name,'OutletReadings');
  assert.equal(latest.conditionalFormattingRules[0].ranges[0],'B4:B6');
  assert.equal(latest.dataValidations[0].ranges[0],'C4:C6');
  assert.deepEqual(latest.drawings.find(d=>d.chart).chart.plots[0].series[0].values,[12,24,18]);
  assert.equal(latest.review.classicComments[0].ref,'C4');
  assert.equal(latest.merges[0].startRow,8);
  assert.equal(latest.merges[0].endColumn,3);
  const cells=grid(book,imported);
  assert.equal(cells.A1.value,'Reservoir 104 inspection');
  assert.equal(cells.B5.value,'24.0 kPa');
  assert.equal(cells.B5.conditionalFormatting.style.backgroundColor.toLowerCase(),'#ffe1a8');
  assert.equal(cells.E4.rawValue,'44561');
  assert.equal(cells.E4.value,'2026-01-01');
  assert.equal(cells.E8.formula,"'Local readings (2)'!B4+'Local readings (2)'!B5");
  assert.equal(cells.E8.value,'36');
  assert.equal(cells.E9.value,'54');
  assert.equal(grid(book,'workbook:sheet:1').B4.value,'100');
  assert.equal(grid(book,'workbook:sheet:2').B2.value,'150');
  assert.equal(book.ast().workbook.definedNames.find(item=>item.name==='StationPressure').formula,"'Local readings (2)'!$B$4:$B$6");
}

test('XLSX-E111 copies one complete worksheet into a different native workbook with safe resource/style/name mappings',()=>{
  const original=source();
  const selected=transfer(original);
  const incoming=target();
  assert.ok(selected.parts.some(part=>part.contentType.includes('chart')));
  assert.ok(selected.parts.some(part=>part.contentType.includes('comments')));
  for(const part of selected.parts) assert.doesNotMatch(Buffer.from(part.base64,'base64').toString(),/UNRELATED-FIELD-NOTES/);
  const result=incoming.apply({kind:'workbook.importWorksheet',transfer:selected});
  assert.equal(result.changed,true);
  checkReopened(incoming);
  incoming.undo();
  assert.deepEqual(incoming.serialize(),readFileSync(destination));
  incoming.redo();
  const saved=incoming.save();
  checkReopened(target(saved));
  const parts=unzipSync(saved);
  const chart=Object.entries(parts).find(([name])=>name.endsWith('/chart1-import-3.xml'))?.[1];
  assert.match(Buffer.from(chart).toString(),/Local readings \(2\)(?:&apos;|')!\$B\$4:\$B\$6/u);
  for(const part of Object.values(parts)) assert.doesNotMatch(Buffer.from(part).toString(),/UNRELATED-FIELD-NOTES/);
  assert.deepEqual(original.serialize(),readFileSync(origin));
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx104-native-cross-file-copy-reopened.xlsx'),saved);
});

test('A locked target and a source with unresolved sibling formula dependencies leave both workbooks intact',()=>{
  const original=source();
  assert.throws(()=>transfer(original,'workbook:sheet:2'),/跨表依赖/u);
  const selected=transfer(original);
  const destination=target();
  destination.apply({kind:'workbook.setSecurity',lockStructure:true});
  const before=destination.serialize();
  assert.throws(()=>destination.apply({kind:'workbook.importWorksheet',transfer:selected}),/结构受保护/u);
  assert.deepEqual(destination.serialize(),before);
});

test('K2-047 repeated imports keep independent image relationships, local names and 1904 dates',()=>{
  const src=source(),dest=target(), png=readFileSync(join(fixtures,'xlsx-97-new-floating.png'));
  src.apply({kind:'sheet.addImage',sheetId:'workbook:sheet:1',name:'photo',
    anchor:{kind:'oneCell',from:{row:12,column:3},width:60,height:36},
    mimeType:'image/png',dataBase64:png.toString('base64')});
  const before=src.serialize(),pkg=transfer(src);
  for(let i=0;i<2;i++)dest.apply({kind:'workbook.importWorksheet',transfer:pkg});
  const bytes=dest.serialize(),reopened=target(bytes),parts=unzipSync(bytes);
  assert.deepEqual(before,src.serialize());
  for(const [index,suffix] of [[3,2],[4,3]]){
    const id='workbook:sheet:'+index;
    const tab=workbench(reopened).sheets[index-1];
    const name='Local readings ('+suffix+')';
    assert.equal(tab.name,name);
    assert.equal(tab.tables[0].name,'OutletReadings_'+suffix);
    assert.equal(tab.drawings.filter(d=>d.kind==='image').length,1);
    assert.deepEqual(tab.drawings.find(d=>d.chart).chart.plots[0].series[0].values,[12,24,18]);
    const local=reopened.ast().workbook.definedNames.filter(n=>n.name==='StationPressure'&&n.scope.sheetId===id);
    assert.deepEqual(local.map(n=>n.formula),["'"+name+"'!$B$4:$B$6"]);
    const cells=grid(reopened,id);
    assert.equal(cells.E4.rawValue,'44561');
    assert.equal(cells.E4.value,'2026-01-01');
    assert.equal(cells.E9.value,'54');
    const image='image1-import-'+index+'.png';
    assert.deepEqual(Buffer.from(parts['xl/media/'+image]),png);
    const links=Object.entries(parts).filter(([key,data])=>key.endsWith('.rels')&&Buffer.from(data).toString().includes(image));
    assert.equal(links.length,1);
    assert.ok(links[0][0].includes('-import-'+index+'.xml.rels'));
  }
  dest.undo();checkReopened(dest);dest.redo();
  assert.deepEqual(unzipSync(dest.serialize()),parts);
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx104-repeat-transfer.xlsx'),bytes);
  for (const session of [src,dest,reopened])session.close();
});
