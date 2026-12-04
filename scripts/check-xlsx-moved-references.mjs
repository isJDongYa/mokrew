import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {unzipSync} from 'fflate';

const filename=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx','xlsx-112-native-relative-owners.xlsx');
const output=resolve(process.argv[3] ?? 'dist/test-results/xlsx-moved-references');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'session.js')).href);
const {rewriteXlsxMovedFormulaReferences}=await import(pathToFileURL(join(tree,'spreadsheet/formulaReferences.js')).href);
const bytes=readFileSync(filename);
const open=(original=bytes)=>createXlsxDocumentSession(filename,original);
const source='workbook:sheet:1';
const target='workbook:sheet:2';
const report='workbook:sheet:3';
const split="('Measurement line'!$A$2:$A$2,'Reserve line'!$D$8:$D$9,'Measurement line'!$A$5:$A$6)";
const movedReference="'Reserve line'!$D$8>15";
const cut=(book,destinationSheetId=target,destinationCell='D8')=>book.apply({kind:'sheet.moveRange',sourceSheetId:source,
  destinationSheetId,range:'A3:A4',destinationCell});
const grid=(book,sheet)=>Object.fromEntries(book.readWorkbookView({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:13,columnCount:12})
  .rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));

function check(book){
  const r=grid(book,report);
  assert.equal(r.A2.formula,"'Reserve line'!$D$8");
  assert.equal(r.A2.value,'20');
  assert.equal(r.B2.formula,`SUM(${split})`);
  assert.equal(r.B2.value,'150');
  assert.equal(r.C2.formula,'SUM(ReadingPoints)');
  assert.equal(r.C2.value,'150');
  assert.equal(grid(book,source).C3.formula,"'Reserve line'!D8+$B$2");
  assert.equal(grid(book,target).D8.value,'20');
  assert.equal(r.A5.hyperlink.location,"'Reserve line'!D8");
  const native=book.readWorkbookView({view:'workbench'}).workbook.sheets[2];
  assert.deepEqual(native.conditionalFormattingRules[0].formulas,[movedReference]);
  assert.equal(native.dataValidations[0].formula1,movedReference);
  assert.equal(native.sparklines[0].dataFormula,"'Reserve line'!D8:D9");
  assert.deepEqual(native.drawings[0].chart.plots[0].series[0].values,[10,20,30,40,50]);
  assert.equal(book.ast().workbook.definedNames.find(row=>row.name==='ReadingPoints').formula,split);
}

test('XLSX-E135 partially moving a range retargets native cells, names, chart and sparkline references, rule formulas and links',()=>{
  const book=open();
  assert.ok(cut(book).changedParts.includes('xl/charts/chart1.xml'));
  assert.equal(book.state().legacyFallbackCount,0);
  check(book);
  book.undo();
  assert.deepEqual(book.serialize(),bytes);
  book.redo();
  const saved=book.save();
  const pkg=unzipSync(saved);
  const chart=Buffer.from(pkg['xl/charts/chart1.xml']).toString();
  assert.ok(chart.includes(split));
  const worksheet=Buffer.from(pkg['xl/worksheets/sheet3.xml']).toString();
  assert.match(worksheet,/<xm:f>'Reserve line'!D8:D9<\/xm:f>/u);
  check(open(saved));
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx112-native-moved-references-reopened.xlsx'),saved);
});

test('overlapping movement retains one reference to each surviving cell and rewrites multi-sheet spans consistently',()=>{
  const book=open();
  cut(book,source,'A4');
  assert.deepEqual(['A2','A4','A5','A6'].map(ref=>grid(book,source)[ref]?.value),['10','20','30','50']);
  assert.equal(grid(book,report).B2.value,'110');
  assert.equal(grid(book,report).C2.value,'110');
  const movement={source:{start:{row:3,column:1},end:{row:4,column:1}},destination:{start:{row:8,column:4},end:{row:9,column:4}},
    sourceName:'Measurement line',destinationName:'Reserve line',rowDelta:5,columnDelta:3,sheetNames:['Measurement line','Reserve line','Field analysis']};
  assert.equal(rewriteXlsxMovedFormulaReferences("SUM('Measurement line:Reserve line'!$A$3)",movement,'Field analysis','Field analysis'),
    "SUM(('Reserve line'!$D$8,'Reserve line'!$A$3))");
  const external="SUM('[2]Measurement line'!$A$3)+LEN(\"'Measurement line'!A3\")";
  assert.equal(rewriteXlsxMovedFormulaReferences(external,movement,'Field analysis','Field analysis'),external);
});
