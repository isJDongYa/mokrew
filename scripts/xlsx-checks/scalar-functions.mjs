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
const checkFiles = documentCheck('xlsx', 'scalar-functions');
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { activationCell, caseId, expectedCaseFormula, matchScalarValue, scalarCell, scalarFormulaCases,
  scalarFormulaFixtures, scalarFunctionName, scalarSheetName } from '../xlsx-scalar-standard-cases.mjs';
import { eastAsianCaseFamily, eastAsianFormulaFixtures } from '../xlsx-east-asian-formula-cases.mjs';
import { matrixFormulaCases, matrixFormulaFixtures, matrixFunctionName, matrixRanges, followerFormula, followerFormulaCell }
  from '../xlsx-matrix-formula-cases.mjs';
import { scientificFormulaCases, scientificFormulaFixtures } from '../xlsx-scientific-formula-cases.mjs';

const fixtureDir = checkFiles.fixtures;
const output = checkFiles.output;
const east = process.env.MOKREW_XLSX_FUNCTION_GROUP === 'east';
const matrix = process.env.MOKREW_XLSX_FUNCTION_GROUP === 'matrix';
const scientific = process.env.MOKREW_XLSX_FUNCTION_GROUP === 'scientific';
const [name] = scientific ? scientificFormulaFixtures : matrix ? matrixFormulaFixtures : east ? eastAsianFormulaFixtures : scalarFormulaFixtures;
const cases = scientific ? scientificFormulaCases : matrix ? matrixFormulaCases : east ? eastAsianCaseFamily : scalarFormulaCases;
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';
const original = readFileSync(join(fixtureDir, name));
const now = () => new Date(2006, 1, 26, 23, 1, 48);
const options = { clock: { now }, random: () => 0.437337454 };
const session = open(name, original, options);
const sheetId = session.ast().workbook.sheets.find(({ name }) => name === scalarSheetName).id;
const cells = source => new Map(source.ast().worksheets.get(sheetId).cells.map(cell => [cell.reference, cell]));
const initial = cells(session);
const change = session.apply({ kind: 'sheet.setTypedCell', sheetId, cell: activationCell, content: { kind: 'number', value: 1 } });
assert.ok(change.changed);
session.apply({ kind: 'workbook.recalculate' });
const revised = cells(session);
const saved = session.save();
const fresh = open(name, saved, options);
const reopened = cells(fresh);
const before = unzipSync(original);
const after = unzipSync(saved);
assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
const normalizedWorkbook = bytes => Buffer.from(bytes).toString()
  .replace(/^(<\?xml [^?>]*encoding=")utf-8"/iu, '$1UTF-8"')
  .replace(/<x:calcPr\b[^>]*\/>/gu, '').replace(/\s+\/>/gu, '/>');
assert.equal(normalizedWorkbook(after['xl/workbook.xml']), normalizedWorkbook(before['xl/workbook.xml']));
for (const part of Object.keys(before).filter(part => !['xl/worksheets/sheet1.xml', 'xl/workbook.xml'].includes(part))) {
  assert.deepEqual(after[part], before[part], part);
}
assert.equal(reopened.get(activationCell).content.value, 1);
const clauses = new Map();
for (let index = 0; index < cases.length; index++) {
  const [clause, formula, expected] = cases[index];
  const proof = clauses.get(clause) ?? [];
  proof.push({ reference: scalarCell(index), formula, expected });
  clauses.set(clause, proof);
}
for (const [clause, rows] of clauses) {
  test(caseId(clause) + ' ' + (matrix ? matrixFunctionName.get(clause) : scalarFunctionName(clause, rows[0].formula)) + ' native calculation and fresh workbook reopen', () => {
    for (const { reference, formula, expected } of rows) {
      const caption = reference + ' = ' + formula;
      const final = reopened.get(reference);
      assert.equal(initial.get(reference).content.value, 'Pending', caption);
      const beforeSave = revised.get(reference).content;
      assert.equal(final.content.kind, beforeSave.kind, caption);
      assert.equal(final.content.value ?? final.content.code, beforeSave.value ?? beforeSave.code, caption);
      assert.equal(final.formula.text, expectedCaseFormula(formula), caption);
      const actual = final.content.value ?? final.content.code;
      assert.ok(matchScalarValue(actual, expected, now), caption + ': ' + JSON.stringify({ actual, expected }));
    }
  });
}
if (matrix) test('cached native array groups recreate all follower cells and refresh downstream references', () => {
  for (const [range, formula, values] of matrixRanges) {
    const anchor = range.split(':')[0];
    const rowStart = Number(anchor.slice(1));
    const anchorSource = reopened.get(anchor);
    assert.equal(anchorSource.formula.kind, 'array');
    assert.equal(anchorSource.formula.range.reference, range);
    assert.equal(anchorSource.formula.text, formula);
    for (const [row, list] of values.entries()) {
      for (const [column, expected] of list.entries()) {
        const address = 'JK'[column] + String(rowStart + row);
        const cell = reopened.get(address);
        assert.ok(matchScalarValue(cell?.content.value, expected), address + ' ' + JSON.stringify(cell?.content));
        assert.equal(cell.content.value, revised.get(address).content.value);
        if (address !== anchor) assert.equal(cell.formula, undefined, address);
      }
    }
  }
  assert.equal(initial.get('J6').content.value, -99);
  assert.equal(initial.has('J12'), false);
  assert.equal(reopened.get(followerFormulaCell).formula.text, followerFormula);
  assert.equal(reopened.get(followerFormulaCell).content.value, 32);
});
mkdirSync(output, { recursive: true });
writeFileSync(join(output, 'native-' + name), saved);
