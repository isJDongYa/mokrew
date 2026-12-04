import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve, sep } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { activationCell, caseId, expectedCaseFormula, matchScalarValue, scalarCell, scalarSheetName } from './xlsx-scalar-standard-cases.mjs';
import { metadataCaseAddress, metadataFormulaCases as cases, metadataFormulaFixtures as fixtures } from './xlsx-metadata-formula-cases.mjs';

const fixtureDir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-metadata-formulas');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const path = join(fixtureDir, fixtures[0]);
const source = readFileSync(path);
const engine = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { createXlsxDocumentSession: open } = await import(pathToFileURL(engine));
const options = { formulaEnvironment: { documentPath: path, release: '0.5.0', openWorksheetCount: () => 2 } };
const session = open(path, source, options);
const sheetId = session.ast().workbook.sheets.find(({ name }) => name === scalarSheetName).id;
const cells = workbook => new Map(workbook.ast().worksheets.get(sheetId).cells.map(cell => [cell.reference, cell]));
const content = (workbook, address) => {
  const item = cells(workbook).get(address)?.content;
  return item?.value ?? item?.code;
};
const initial = cells(session);
session.apply({ kind: 'sheet.setTypedCell', sheetId, cell: activationCell, content: { kind: 'number', value: 1 } });
session.apply({ kind: 'workbook.recalculate' });
assert.equal(session.state().legacyFallbackCount, 0);
assert.equal(session.state().nativeAst, true);
const revised = cells(session);
const saved = session.save();
const reopened = open(path, saved, options);
const after = cells(reopened);
const args = { view: 'grid', sheet: sheetId, rowStart: 1, columnStart: 1, rowCount: 70, columnCount: 9 };
const projectedCells = workbook => new Map(workbook.readWorkbookView(args).rows.flatMap(row => row.cells).map(cell => [cell.ref, cell]));
const beforeZip = unzipSync(source);
const afterZip = unzipSync(saved);
assert.deepEqual(Object.keys(afterZip).sort(), Object.keys(beforeZip).sort());
for (const part of Object.keys(beforeZip).filter(part => !['xl/worksheets/sheet1.xml', 'xl/workbook.xml'].includes(part))) {
  assert.deepEqual(afterZip[part], beforeZip[part], part);
}
const resultCases = new Map();
for (const [index, [clause, formula, expected]] of cases.entries()) {
  const bucket = resultCases.get(clause) ?? [];
  bucket.push([scalarCell(index), formula, expected]);
  resultCases.set(clause, bucket);
}
for (const [clause, list] of resultCases) {
  test(caseId(clause) + ' recalculates with the proper native reference, style and environment', () => {
    for (const [address, formula, expected] of list) {
      const label = address + ' = ' + formula;
      assert.equal(initial.get(address).content.value, 'Pending', label);
      assert.equal(after.get(address).content.kind, revised.get(address).content.kind, label);
      assert.equal(after.get(address).content.value ?? after.get(address).content.code,
        revised.get(address).content.value ?? revised.get(address).content.code, label);
      assert.equal(after.get(address).formula.text, expectedCaseFormula(formula), label);
      assert.ok(matchScalarValue(content(reopened, address), expected), label + ' actual ' + JSON.stringify(content(reopened, address))
        + ' expected ' + JSON.stringify(expected));
    }
  });
}

test('display hyperlink activations survive native writeback without changing relationship parts', () => {
  for (const workbook of [session, reopened]) {
    const paint = projectedCells(workbook);
    const record = formula => paint.get(metadataCaseAddress(formula))?.hyperlink;
    assert.deepEqual(record('HYPERLINK("#Destination!C6","Jump to destination")'),
      { kind: 'internal', location: 'Destination!C6', activation: 'allowed' });
    assert.deepEqual(record('HYPERLINK(H22,H23)'),
      { kind: 'external', target: 'https://example.com/report', activation: 'allowed', scheme: 'https' });
    assert.equal(record('HYPERLINK(H22,NA())'), undefined);
    assert.equal(record('HYPERLINK("javascript:alert(1)","Blocked URL")').activation, 'blocked');
    assert.deepEqual(record('HYPERLINK("./' + fixtures[1] + '","Open local workbook")'),
      { kind: 'external', target: './' + fixtures[1], activation: 'confirmation-required', localPath: join(fixtureDir, fixtures[1]) });
  }
});

test('current viewport, filename, width, calculation mode and latest edited cell use workbook runtime state', () => {
  const matches = reopened.ast().worksheets.get(sheetId).columnRanges;
  const columnWidth = matches.find(({ min, max }) => min <= 8 && max >= 8).width;
  reopened.apply({ kind: 'sheet.setTypedCell', sheetId, cell: 'I2', content: { kind: 'number', value: 142 } });
  reopened.apply({ kind: 'sheet.setCell', sheet: sheetId, cell: 'I4', value: null, formula: { kind: 'normal', text: 'CELL("width",H5)' } });
  reopened.apply({ kind: 'sheet.setCell', sheet: sheetId, cell: 'I5', value: null, formula: { kind: 'normal', text: 'INFO("directory")' } });
  reopened.apply({ kind: 'sheet.setCell', sheet: sheetId, cell: 'I6', value: null, formula: { kind: 'normal', text: 'CELL("filename",H5)' } });
  reopened.apply({ kind: 'workbook.setCalculation', mode: 'manual' });
  reopened.apply({ kind: 'sheet.setTypedCell', sheetId, cell: 'I2', content: { kind: 'number', value: 369 } });
  reopened.apply({ kind: 'workbook.recalculate', formulaViewport: { sheetId, reference: 'D9' } });
  assert.equal(content(reopened, 'I4'), Math.round(columnWidth));
  assert.equal(content(reopened, 'I5'), dirname(path) + sep);
  assert.equal(content(reopened, 'I6'), dirname(path) + sep + '[' + fixtures[0] + ']' + scalarSheetName);
  assert.equal(content(reopened, metadataCaseAddress('CELL("contents")')), 369);
  assert.equal(content(reopened, metadataCaseAddress('INFO("origin")')), '$A:$D$9');
  assert.equal(content(reopened, metadataCaseAddress('INFO("recalc")')), 'Manual');
  const cold = open(path, reopened.save(), options);
  assert.equal(content(cold, metadataCaseAddress('INFO("origin")')), '$A:$D$9');
  assert.equal(content(cold, metadataCaseAddress('CELL("contents")')), 369);
  assert.equal(reopened.state().legacyFallbackCount, 0);
});

mkdirSync(output, { recursive: true });
writeFileSync(join(output, 'native-' + fixtures[0]), saved);
