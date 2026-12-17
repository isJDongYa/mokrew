import assert from 'node:assert/strict';
import { withPivotOutputs } from './xlsx-pivot-test-source.mjs';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { activationCell, expectedCaseFormula, scalarCell, scalarSheetName } from './xlsx-scalar-standard-cases.mjs';
import { pivotMetadataCases, pivotMetadataFixtures } from './xlsx-pivot-metadata-cases.mjs';

const [name] = pivotMetadataFixtures;
const fixtureDir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-pivot-metadata');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const engine = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { createXlsxDocumentSession: open } = await import(pathToFileURL(engine));
const path = join(fixtureDir, name);
const sourceBytes = readFileSync(path);
const source = open(path, sourceBytes);
const sheet = label => source.ast().workbook.sheets.find(item => item.name === label).id;
const worksheet = (book, label) => book.ast().worksheets.get(sheet(label));
const cell = (book, address, label = scalarSheetName) => worksheet(book, label).cells.find(cell => cell.reference === address);
const value = (book, address, label) => cell(book, address, label)?.content?.value;
const typed = (label, cell, value) => ({ kind: 'sheet.setTypedCell', sheetId: sheet(label), cell, content: { kind: 'number', value } });
const reports = [['Compact report', 'B4'], ['Outline report', 'B4'], ['Tabular report', 'C4']];
const view = (book, [label, cell]) => book.readWorkbookView({ view: 'pivotDetails', sheet: sheet(label), cell });
const sourceMetadata = reports.map(report => view(source, report));
assert.equal(source.state().nativeAst, true);
source.apply(typed(scalarSheetName, activationCell, 1));
source.apply({ kind: 'workbook.recalculate' });
assert.equal(source.state().legacyFallbackCount, 0);
const bytes = source.save();
const reopened = open(path, bytes);
assert.deepEqual(reports.map(report => view(reopened, report)), sourceMetadata);
const catalog = reopened.ast().workbook.advancedData;
const [cache] = catalog.pivotCacheDefinitions;
const [compact, outline, tabular] = catalog.pivotTables;
const attached = unzipSync(sourceBytes);
const saved = unzipSync(bytes);

test('XLSX-P215 reads compact, outline, and tabular PivotTable layout flags and native displayed cells', () => {
  assert.deepEqual(catalog.pivotTables.map(table => table.layout.mode), ['compact', 'outline', 'tabular']);
  assert.deepEqual(compact.layout, { mode: 'compact', compact: true, outline: false, compactData: true, outlineData: false, indent: 2 });
  assert.deepEqual(outline.layout, { mode: 'outline', compact: false, outline: true, compactData: false, outlineData: true, indent: 2 });
  assert.deepEqual(tabular.layout, { mode: 'tabular', compact: false, outline: false, compactData: false, outlineData: false, indent: 2 });
  assert.equal(value(reopened, 'B6', 'Compact report').text, 'Core');
  assert.equal(value(reopened, 'C6', 'Outline report').text, 'January');
  assert.equal(value(reopened, 'C6', 'Tabular report').text, 'East');
  assert.equal(value(reopened, 'D6', 'Tabular report').text, '200–299');
});

test('XLSX-P216 reads native subtotal, calculation source, item scopes, and displayed result modes', () => {
  assert.deepEqual(tabular.dataFields.map(item => [item.name, item.field, item.subtotal, item.showDataAs]), [
    ['Sum of Amount', 2, 'sum', 'normal'], ['Total Charges', 4, 'sum', 'normal'], ['Share of Amount', 2, 'sum', 'percentOfTotal'],
  ]);
  assert.deepEqual(compact.fields[0].subtotals, ['sum']);
  assert.equal(cache.fields[4].formula, 'Amount*0.15');
  assert.equal(cache.fields[4].databaseField, false);
  assert.equal(cache.calculatedItems[0].formula, 'A+B');
  assert.deepEqual(cache.calculatedItems[0].area.references, [{ field: 3, selected: true, byPosition: false, members: [2] }]);
  assert.equal(value(reopened, 'F9', 'Tabular report'), 112.5);
  assert.equal(value(reopened, 'G8', 'Tabular report'), 0.4);
});

test('XLSX-P217 reads date, numeric, and manually grouped fields as linked native items', () => {
  const [, , , , , numeric, dates, groups] = cache.fields;
  assert.deepEqual([numeric.group.base, numeric.group.range.kind, numeric.group.range.interval], [2, 'range', 100]);
  assert.deepEqual([numeric.group.range.start, numeric.group.range.end, numeric.group.items[2]], [0, 499, '200–299']);
  assert.deepEqual([dates.group.base, dates.group.range.kind, dates.group.items], [1, 'months', ['January', 'February']]);
  assert.equal(dates.group.range.startDate, '2026-01-01T00:00:00Z');
  assert.deepEqual([groups.group.base, groups.group.members, groups.group.items], [3, [0, 0, 1], ['Core', 'Special']]);
  assert.equal(value(reopened, 'D6'), 300);
  assert.equal(value(reopened, 'D7'), 300);
  assert.equal(value(reopened, 'D9'), 30);
});

test('XLSX-P220 preserves the same relationship and cache association from every report through writeback', () => {
  assert.equal(catalog.pivotCacheDefinitions.length, 1);
  assert.equal(cache.partPath, 'xl/pivotCache/shipment-cache.xml');
  assert.equal(cache.records.partPath, 'xl/pivotCache/shipment-records.xml');
  for (const table of [compact, outline, tabular]) {
    assert.equal(table.cacheId, 901);
    assert.equal(table.cachePartPath, cache.partPath);
  }
  for (const report of reports) {
    assert.deepEqual(view(reopened, report).dependencies.map(item => item.name), ['ShipmentCompact', 'ShipmentOutline', 'ShipmentTabular']);
  }
  for (const part of Object.keys(attached).filter(part => /pivot(?:Cache|Tables)|sheet[345]\.xml/u.test(part))) {
    assert.deepEqual(saved[part], attached[part], part);
  }
});

test('XLSX-V020 recalculates all three dependent reports on one real cache and reopens every native formula result', () => {
  for (const [index, [, formula, expected]] of pivotMetadataCases.entries()) {
    const address = scalarCell(index);
    assert.equal(cell(reopened, address).formula.text, expectedCaseFormula(formula), address);
    assert.equal(value(reopened, address), expected, address + ' = ' + formula);
  }
  const editing = open(path, bytes);
  editing.apply(typed('Shipment source', 'C2', 1111));
  assert.equal(value(editing, 'D5'), 750);
  assert.equal(value(editing, 'D11'), 750);
  const changes=[typed('Compact report', 'C9', 800),typed('Outline report', 'D9', 850),typed('Tabular report', 'F9', 135)];
  for (const change of changes) assert.throws(()=>editing.apply(change),/透视表单元格/u);
  const refreshed=open(path,withPivotOutputs(editing,changes));
  refreshed.apply({kind:'workbook.recalculate'});
  assert.deepEqual(['D5', 'D11', 'D8'].map(ref => value(refreshed, ref)), [800, 850, 135]);
  assert.equal(refreshed.state().legacyFallbackCount,0);
  const copy = open(path, refreshed.save());
  assert.deepEqual(['D5', 'D11', 'D8'].map(ref => value(copy, ref)), [800, 850, 135]);
  assert.deepEqual(copy.ast().workbook.advancedData.pivotCacheDefinitions[0].records, cache.records);
  assert.equal(editing.state().legacyFallbackCount, 0);
});

mkdirSync(output, { recursive: true });
writeFileSync(join(output, 'native-' + name), bytes);
