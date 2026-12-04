import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {unzipSync,zipSync} from 'fflate';

const filename='xlsx-120-native-chart-relocation.xlsx';
const path=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx',filename);
const output=resolve(process.argv[3] ?? 'dist/test-results/xlsx-chart-sheet');
const {createXlsxDocumentSession}=await import(pathToFileURL(resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree',
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const bytes=readFileSync(path);
const open=(source=bytes)=>createXlsxDocumentSession(path,source);
const id='workbook:sheet:1';
const model=book=>book.readWorkbookView({view:'workbench'}).workbook.sheets;
const drawing=(book,source,name)=>model(book).find(item=>item.id===source).drawings.find(item=>item.name===name);
const relocate=(book,name,title)=>book.apply({kind:'sheet.moveChartToSheet',sheetId:id,drawingId:drawing(book,id,name).id,name:title});
const selected='Nearby stations';
const other='Secondary view';
const standalone='Pressure chart sheet';
const originalChartPart='xl/charts/chart1.xml';

test('XLSX-E255 moves the selected native chart into its own chart sheet without replacing its chart part',async()=>{
  const book=open();
  const check=relocate(book,selected,standalone);
  assert.equal(book.state().legacyFallbackCount,0);
  assert.equal(check.revision,1);
  assert.ok(check.changedParts.some(part=>part.includes('chartsheets/')));
  const sheets=model(book);
  assert.deepEqual(sheets.map(sheet=>[sheet.name,sheet.kind]),[['Local readings','worksheet'],['Field notes','worksheet'],[standalone,'chartSheet']]);
  assert.deepEqual(sheets[0].drawings.map(item=>item.name),[other]);
  assert.deepEqual(sheets[2].drawings.map(item=>item.name),[selected]);
  assert.deepEqual(sheets[2].drawings[0].chart.plots[0].series[0].values,[12,24,18]);
  book.undo();
  assert.deepEqual(book.serialize(),bytes);
  book.redo();
  const workbook=book.save();
  const saved=unzipSync(workbook);
  const before=unzipSync(bytes);
  assert.deepEqual(saved[originalChartPart],before[originalChartPart]);
  const chartSheet=Object.keys(saved).find(part=>part.startsWith('xl/chartsheets/') && !part.endsWith('.rels'));
  const newDrawing=Object.keys(saved).find(part=>part.startsWith('xl/drawings/drawing-chart-sheet-') && part.endsWith('.xml'));
  assert.ok(chartSheet && newDrawing);
  assert.match(Buffer.from(saved[newDrawing]).toString(),/<xdr:absoluteAnchor>/u);
  assert.match(Buffer.from(saved[chartSheet]).toString(),/<chartsheet.*<drawing r:id="rIdDrawing1"/u);
  const reopened=open(workbook);
  assert.equal(model(reopened)[2].kind,'chartSheet');
  assert.deepEqual(model(reopened)[2].drawings[0].chart.plots[0].series[0].values,[12,24,18]);
  for(const part of [chartSheet,newDrawing]){
    const schema=await reopened.validateSchema({part});
    assert.equal(schema.checkedParts,1);
    assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
  }
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx120-native-chart-sheet-reopened.xlsx'),workbook);
});

test('removes an empty source drawing safely, preserves relative chart refs, and rejects invalid or protected destinations',()=>{
  const parts=unzipSync(bytes);
  const chart=Buffer.from(parts[originalChartPart]).toString().replaceAll("'Local readings'!",'');
  parts[originalChartPart]=new TextEncoder().encode(chart);
  const workbook=open(zipSync(parts));
  const before=workbook.serialize();
  assert.throws(()=>relocate(workbook,selected,'Field notes'),/Duplicate XLSX sheet name|重复/u);
  assert.deepEqual(workbook.serialize(),before);
  relocate(workbook,selected,standalone);
  relocate(workbook,other,'Secondary chart sheet');
  const saved=workbook.save();
  const archive=unzipSync(saved);
  assert.equal(model(open(saved))[0].drawings.length,0);
  assert.ok(!archive['xl/drawings/drawing1.xml']);
  assert.ok(archive['xl/comments/comment1.xml']);
  assert.match(Buffer.from(archive[originalChartPart]).toString(),/Local readings(?:'|&apos;)!\$B\$4:\$B\$6/u);
  const protectedBook=open();
  protectedBook.apply({kind:'workbook.setSecurity',lockStructure:true});
  const protectedBytes=protectedBook.serialize();
  assert.throws(()=>relocate(protectedBook,selected,standalone),/结构受保护/u);
  assert.deepEqual(protectedBook.serialize(),protectedBytes);
});
