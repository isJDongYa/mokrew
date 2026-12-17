import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const fixtureDir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-cut-range');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const file = join(fixtureDir, 'xlsx-68-native-cut-reference-routing.xlsx');
const original = readFileSync(file);
const open = (bytes = original) => createXlsxDocumentSession(file, bytes);
const source = 'workbook:sheet:1';
const report = 'workbook:sheet:2';
const destination = 'workbook:sheet:3';
const move = (other = destination, destinationCell = 'C3') => ({
  kind: 'sheet.moveRange', sourceSheetId: source, destinationSheetId: other, range: 'A2:B3', destinationCell,
});
function cell(session, sheet, ref) {
  return session.readWorkbookView({ view: 'grid', sheet, rowStart: 1, columnStart: 1, rowCount: 12, columnCount: 8 })
    .rows.flatMap(row => row.cells).find(cell => cell.ref === ref);
}

test('XLSX-E058 native range movement retargets scoped formulas and names, saves, and is one undoable command', () => {
  const session = open();
  const result = session.apply(move());
  assert.deepEqual(result.changedParts, ['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml']);
  assert.equal(session.state().revision, 1);
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.equal(session.state().nativeAst, true);
  assert.ok(!cell(session, source, 'B2')?.occupied);
  assert.equal(cell(session, source, 'C2').formula, "'Line 2''s reserves'!$C$3");
  assert.equal(cell(session, report, 'A2').formula, "'Line 2''s reserves'!D3");
  assert.equal(cell(session, destination, 'D4').formula, "C4*'Intake calibration'!$A$7");
  assert.equal(cell(session, destination, 'D4').rawValue, '200');
  session.undo();
  assert.equal(session.state().revision, 0);
  assert.deepEqual(session.serialize(), original);
  assert.equal(cell(session, source, 'B2').formula, 'A2*3');
  assert.equal(cell(session, destination, 'C3').rawValue, '25');
  session.redo();
  assert.equal(session.state().revision, 1);
  const saved = session.save();
  const reopened = open(saved);
  assert.equal(reopened.ast().workbook.definedNames.find(item => item.name === 'FirstIntake')?.formula, "'Line 2''s reserves'!$C$3");
  assert.equal(cell(reopened, destination, 'D4').formula, "C4*'Intake calibration'!$A$7");
  assert.equal(cell(reopened, destination, 'D4').value, '200.0 kPa');
  assert.equal(cell(reopened, destination, 'D4').style.backgroundColor.toLowerCase(), '#ddefd8');
  assert.equal(cell(reopened, report, 'A2').rawValue, '12');
  assert.ok(!cell(reopened, source, 'B2')?.occupied);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'xlsx-68-native-cut-undo-and-reopened.xlsx'), saved);
});

test('range move rejects invalid destinations and protection without modifying either worksheet', () => {
  let session = open();
  assert.throws(() => session.apply(move(destination, 'XFD1048576')), /outside A1:XFD1048576/u);
  assert.deepEqual(session.serialize(), original);
  for (const sheetId of [source, destination]) {
    session = open();
    session.apply({ kind: 'sheet.setProtection', sheetId, protection: { sheet: true, formatCells: false } });
    const before = session.serialize();
    assert.throws(() => session.apply(move()), /工作表受保护，单元格 (?:A2|C3) 已锁定/u);
    assert.deepEqual(session.serialize(), before);
    assert.equal(cell(session, source, 'B2').formula, 'A2*3');
    assert.equal(cell(session, destination, 'C3').rawValue, '25');
    assert.equal(session.state().revision, 1);
  }
});

test('U-B03 cut moves a table data cell while preserving structural rows and the table definition', () => {
  const path = join(fixtureDir,'xlsx-04-tables-validation-review.xlsx');
  const bytes = readFileSync(path);
  const session = createXlsxDocumentSession(path,bytes);
  const definition = book => [...book.ast().worksheets.values()][0].tables;
  const before = definition(session);
  assert.equal(before[0].range,'A3:F21');
  const change = (range,destinationCell) => ({kind:'sheet.moveRange',sourceSheetId:source,destinationSheetId:source,range,destinationCell});
  for (const [range,to] of [['A3:B3','I4'],['B5:C5','F7'],['G4:H4','A3'],['F4:G4','J4']]) {
    assert.throws(()=>session.apply(change(range,to)),/表格数据区/u);
    assert.deepEqual(session.serialize(),bytes);
  }
  const verify = book => {
    assert.equal(book.state().legacyFallbackCount,0);
    assert.equal(book.state().nativeAst,true);
    assert.ok(!cell(book,source,'C5')?.occupied);
    assert.equal(cell(book,source,'H4').rawValue,'17.6');
    assert.equal(cell(book,source,'C4').rawValue,'17');
    assert.deepEqual(definition(book),before);
  };
  session.apply(change('C5:C5','H4'));
  verify(session);
  session.undo();
  assert.deepEqual(session.serialize(),bytes);
  session.redo();
  verify(session);
  const saved=session.save();
  const reopened=createXlsxDocumentSession(path,saved);
  verify(reopened);
  reopened.apply(change('H4:H4','C5'));
  assert.equal(cell(reopened,source,'C5').rawValue,'17.6');
  assert.ok(!cell(reopened,source,'H4')?.occupied);
  assert.deepEqual(definition(reopened),before);
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx-04-cut-table-cell.xlsx'),saved);
});
