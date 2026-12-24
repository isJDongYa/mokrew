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
import { documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'pivot-formulas');
import assert from 'node:assert/strict';
import { withPivotOutputs } from '../xlsx-pivot-test-source.mjs';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { activationCell, caseId, expectedCaseFormula, scalarCell, scalarSheetName } from '../xlsx-scalar-standard-cases.mjs';
import { pivotFormulaCases, pivotFormulaFixtures } from '../xlsx-pivot-formula-cases.mjs';

const [fixture] = pivotFormulaFixtures;
const fixtureDir = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';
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
  const after = open(path, refreshed.save());
  assert.equal(value(after, 'D8'), 11111);
  assert.equal(value(after, 'E3', sheetId('Sales detail')), 7777);
  assert.deepEqual(after.ast().workbook.advancedData.pivotCacheDefinitions,
    source.ast().workbook.advancedData.pivotCacheDefinitions);
});

const missingAxis = (change = x => x, cells = x => x) => {
  const parts = unzipSync(sourceBytes);
  const report = 'xl/pivotTables/sales-report.xml', sheet = 'xl/worksheets/sheet3.xml';
  const xml = strFromU8(parts[report]);
  const compact = xml.replace(/<rowItems\b[\s\S]*?<\/rowItems>/u, '');
  assert.notEqual(compact, xml);
  parts[report] = strToU8(change(compact));
  parts[sheet] = strToU8(cells(strFromU8(parts[sheet])));
  return zipSync(parts);
};

test('a compact report with one selected page recovers only visible paths when the row index is omitted', t => {
  const doc = open(path, missingAxis());
  t.after(() => doc.close());
  const verify = book => {
    assert.ok(book.ast().workbook.advancedData.pivotTables[0].rowAxis.missingItems);
    for (const [index, [, formula, expected]] of pivotFormulaCases.entries())
      assert.equal(value(book, scalarCell(index)), expected, formula);
  };
  doc.apply(input(scalarSheetName, activationCell, 1));
  verify(doc);
  assert.ok(doc.undo());
  assert.equal(value(doc, 'D5'), 'Pending');
  assert.ok(doc.redo());
  verify(doc);
  for (const mode of ['incremental', 'full']) {
    const again = open(path, doc.compile({ mode }).bytes);
    try {
      again.apply(input(scalarSheetName, 'N28', 73));
      verify(again);
    } finally { again.close(); }
  }
});

for (const [title, part, before, after] of [
  ['unselected page', 'report', ' item="0"', ''],
  ['ambiguous page', 'report', ' h="1"', ''],
  ['explicit empty row index', 'report', '</rowFields>', '</rowFields><rowItems count="0"/>'],
  ['nonadditive measure', 'report', 'subtotal="sum"', 'subtotal="average"'],
  ['changed page selection label', 'sheet', '>North<', '>South<'],
  ['stale subtotal', 'sheet', '>30337<', '>30338<'],
  ['stale total', 'sheet', 'r="B12" s="14" t="n"><x:v>49325<', 'r="B12" s="14" t="n"><x:v>49324<'],
  ['incorrect hierarchy', 'sheet', '>February<', '>Produce<'],
  ['calculated detail instead of literal', 'sheet', '<x:v>10201</x:v>', '<x:f>10201</x:f><x:v>10201</x:v>']
]) test('missing compact row index refuses ' + title, t => {
  const edit = xml => {
    const updated = xml.replace(before, after);
    assert.notEqual(updated, xml);
    return updated;
  };
  const doc = open(path, missingAxis(part === 'report' ? edit : undefined, part === 'sheet' ? edit : undefined));
  t.after(() => doc.close());
  doc.apply(input(scalarSheetName, activationCell, 1));
  for (const cell of ['D5', 'D7', 'D8', 'D12']) assert.equal(value(doc, cell), '#REF!', cell);
});

function reportCalculation(copy = {}, options = '') {
  const parts = unzipSync(missingAxis());
  const workbook = 'xl/workbook.xml';
  parts[workbook] = strToU8(strFromU8(parts[workbook]).replace(/<x:calcPr\b[^>]*\/>/u,
    '<x:calcPr calcId="191029"' + options + '/>'));
  for (const [part, [before, after]] of Object.entries(copy)) {
    const xml = strFromU8(parts[part]);
    assert.ok(xml.includes(before));
    parts[part] = strToU8(xml.replace(before, after));
  }
  return open(path, zipSync(parts));
}

test('a fully evaluated local report keeps the input calculation mode across undo, reuse and both writers', t => {
  const doc = reportCalculation();
  t.after(() => doc.close());
  const mode = doc.ast().workbook.calculation;
  assert.equal(mode.calculationId, 191029);
  assert.equal(mode.fullCalculationOnLoad, false);
  doc.apply(input(scalarSheetName, activationCell, 1));
  assert.equal(value(doc, 'D5'), 49325);
  assert.equal(value(doc, 'D8'), 10201);
  assert.ok(doc.undo());
  assert.equal(value(doc, 'D8'), 'Pending');
  assert.ok(doc.redo());
  doc.apply(input(scalarSheetName, activationCell, 2));
  for (const writer of ['incremental', 'full']) {
    const again = open(path, doc.compile({ mode: writer }).bytes);
    try {
      assert.deepEqual(again.ast().workbook.calculation, mode);
      for (const [index, [, formula, expected]] of pivotFormulaCases.entries())
        assert.equal(value(again, scalarCell(index)), expected, formula);
      again.apply(input(scalarSheetName, activationCell, 0));
      assert.equal(value(again, 'D8'), 'Pending');
    } finally { again.close(); }
  }
});

const cachePart = 'xl/pivotCache/sales-cache.xml';
for (const [reason, change, flags] of [
  ['load requested', {}, ' fullCalcOnLoad="1"'],
  ['incomplete', {}, ' calcCompleted="0"'],
  ['invalid cache', { [cachePart]: ['saveData="1"', 'saveData="1" invalid="1"'] }],
  ['refresh pending', { [cachePart]: ['saveData="1"', 'saveData="1" refreshOnLoad="1"'] }],
  ['volatile expression', { 'xl/worksheets/sheet1.xml': ['IF($E$2=0,', 'IF(OFFSET($E$2,0,0)=0,'] }],
]) test('report results cannot clear a pending calculation with ' + reason, t => {
  const doc = reportCalculation(change, flags);
  t.after(() => doc.close());
  doc.apply(input(scalarSheetName, activationCell, 1));
  const after = open(path, doc.compile({ mode: 'incremental' }).bytes);
  try {
    assert.equal(after.ast().workbook.calculation.fullCalculationOnLoad, true);
    assert.equal(after.ast().workbook.calculation.calculationCompleted, false);
  } finally { after.close(); }
});
