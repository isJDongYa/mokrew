import assert from 'node:assert/strict';
import { withPivotOutputs } from './xlsx-pivot-test-source.mjs';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { activationCell, caseId, expectedCaseFormula, scalarCell, scalarSheetName } from './xlsx-scalar-standard-cases.mjs';
import { pivotFormulaCases, pivotFormulaFixtures } from './xlsx-pivot-formula-cases.mjs';

const [fixture] = pivotFormulaFixtures;
const fixtureDir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-pivot-formulas');
const projectTree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const engine = join(projectTree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { createXlsxDocumentSession: open } = await import(pathToFileURL(engine));
const path = join(fixtureDir, fixture);
const sourceBytes = readFileSync(path);
const source = open(path, sourceBytes);
const sheetId = name => source.ast().workbook.sheets.find(item => item.name === name).id;
const result = (workbook, reference, sheet = sheetId(scalarSheetName)) =>
  workbook.ast().worksheets.get(sheet).cells.find(cell => cell.reference === reference);
const value = (workbook, reference, sheet) => {
  const data = result(workbook, reference, sheet)?.content;
  return data?.value ?? data?.code;
};
const input = (name, cell, number) => ({ kind: 'sheet.setTypedCell', sheetId: sheetId(name), cell, content: { kind: 'number', value: number } });
test(caseId(137) + ' native lookup on persisted report aggregates and visible item paths', () => {
  const catalog = source.ast().workbook.advancedData;
  assert.deepEqual(catalog.pivotTables.map(table => table.name), ['ConfirmedSales', 'NorthByProduct']);
  assert.deepEqual(catalog.pivotTables[0].rowAxis.fields, [1, 2, 3]);
  assert.deepEqual(catalog.pivotTables[0].pageFields.map(field => [field.field, field.selected]), [[0, 0]]);
  for (const index of pivotFormulaCases.keys()) assert.equal(value(source, scalarCell(index)), 'Pending');
  const request = source.apply(input(scalarSheetName, activationCell, 1));
  assert.ok(request.changed);
  assert.equal(source.state().legacyFallbackCount, 0);
  for (const [index, [, formula, expected]] of pivotFormulaCases.entries()) {
    const address = scalarCell(index);
    assert.equal(value(source, address), expected, address + ' = ' + formula);
  }
  const bytes = source.save();
  const reopened = open(path, bytes);
  for (const [index, [, formula, expected]] of pivotFormulaCases.entries()) {
    const address = scalarCell(index);
    assert.equal(result(reopened, address).formula.text, expectedCaseFormula(formula), address);
    assert.equal(value(reopened, address), expected, address + ' = ' + formula);
  }
  const inZip = unzipSync(sourceBytes);
  const after = unzipSync(bytes);
  for (const part of Object.keys(inZip).filter(name => /pivot(?:Cache|Tables)|sheet[23]\.xml/u.test(name))) {
    assert.deepEqual(after[part], inZip[part], part);
  }
  assert.deepEqual(reopened.ast().workbook.advancedData.pivotTables, catalog.pivotTables);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'native-' + fixture), bytes);
});

test('XLSX-P214 preserves pivot row, column, value, and page fields across native save and reopen', () => {
  const paints = workbook => workbook.ast().workbook.advancedData.pivotTables.map(table => ({
    name: table.name, rows: table.rowAxis.fields, columns: table.columnAxis.fields,
    measures: table.dataFields.map(item => [item.field, item.name, item.subtotal]),
    page: table.pageFields.map(item => [item.field, item.selected]),
  }));
  const reopened = open(path, source.serialize());
  const expected = [
    { name: 'ConfirmedSales', rows: [1, 2, 3], columns: [], measures: [[4, 'Sum of Sales', 'sum']], page: [[0, 0]] },
    { name: 'NorthByProduct', rows: [1], columns: [2], measures: [[4, 'Sum of Sales', 'sum']], page: [] },
  ];
  assert.deepEqual(paints(source), expected);
  assert.deepEqual(paints(reopened), expected);
});

test('GETPIVOTDATA respects visible cached worksheet outputs without recomputing or refreshing the source cache', () => {
  const whenEditing = open(path, source.serialize());
  const report = sheetId('Reports');
  assert.equal(value(whenEditing, 'B8', report), 10201);
  whenEditing.apply(input('Sales detail', 'E3', 7777));
  assert.equal(value(whenEditing, 'D8'), 10201);
  assert.equal(value(whenEditing, 'B8', report), 10201);
  const change=input('Reports', 'B8', 11111);
  assert.throws(()=>whenEditing.apply(change),/透视表单元格/u);
  assert.equal(value(whenEditing, 'B8', report),10201);
  const refreshed=open(path,withPivotOutputs(whenEditing,[change]));
  refreshed.apply({kind:'workbook.recalculate'});
  assert.equal(value(refreshed, 'D8'), 11111);
  assert.equal(value(refreshed, 'D9'), 11111);
  assert.equal(refreshed.state().legacyFallbackCount,0);
  const after = open(path, refreshed.save());
  assert.equal(value(after, 'D8'), 11111);
  assert.equal(value(after, 'E3', sheetId('Sales detail')), 7777);
  assert.deepEqual(after.ast().workbook.advancedData.pivotCacheDefinitions,
    source.ast().workbook.advancedData.pivotCacheDefinitions);
  assert.equal(whenEditing.state().legacyFallbackCount, 0);
});
