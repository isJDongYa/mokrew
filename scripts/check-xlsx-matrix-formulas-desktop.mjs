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
import { checkXlsxFormulas } from './check-xlsx-scalar-functions-desktop.mjs';
import { matchScalarValue } from './xlsx-scalar-standard-cases.mjs';
import { followerFormulaCell, matrixFormulaCases, matrixFormulaFixtures, matrixRanges } from './xlsx-matrix-formula-cases.mjs';

export { matrixFormulaFixtures };

async function verifyArrayCells({ select, evaluate, ui, td, shot }) {
  for (const [range, , values] of matrixRanges) {
    const anchor = range.split(':')[0];
    const first = Number(anchor.slice(1));
    for (const [offset, row] of values.entries()) {
      for (const [column, expected] of row.entries()) {
        const reference = 'JK'[column] + String(first + offset);
        await select(reference);
        const display = await evaluate(ui(td(reference)) + '?.innerText.trim()');
        assert.ok(display && matchScalarValue(Number(display), expected), reference + ': ' + display + ' expected ' + expected);
      }
    }
  }
  await select(followerFormulaCell);
  assert.equal(await evaluate(ui(td(followerFormulaCell)) + '?.innerText.trim()'), '32');
  await select('H31');
  await shot('xlsx-42-matrix-array-followers');
}

export const checkXlsxMatrixFormulas = context => checkXlsxFormulas(context, {
  cases: matrixFormulaCases,
  fixtures: matrixFormulaFixtures,
  explicitRecalc: true,
  verifyArrayCells,
});
