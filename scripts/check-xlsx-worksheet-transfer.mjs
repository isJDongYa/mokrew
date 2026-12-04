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
  assert.equal(incoming.state().legacyFallbackCount,0);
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
