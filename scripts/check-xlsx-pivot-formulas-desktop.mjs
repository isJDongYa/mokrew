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
import { checkXlsxFormulas } from './check-xlsx-scalar-functions-desktop.mjs';
import { pivotFormulaCases, pivotFormulaFixtures } from './xlsx-pivot-formula-cases.mjs';

export { pivotFormulaFixtures };
export const checkXlsxPivotFormulas = async context => {
  const { hit, gridValue, until, evaluate, ui, shot } = context;
  let pass = 0;
  await checkXlsxFormulas(context, {
    cases: pivotFormulaCases,
    fixtures: pivotFormulaFixtures,
    async verifyArrayCells() {
      await gridValue('Reports', 'A2', 'Region');
      await gridValue('Reports', 'B2', 'North');
      await gridValue('Reports', 'E4', 'Sum of Sales');
      await gridValue('Reports', 'F4', 'Product');
      await gridValue('Reports', 'E5', 'Month');
      await gridValue('Reports', 'F5', 'Beverages');
      await gridValue('Reports', 'G5', 'Produce');
      await gridValue('Reports', 'B12', '49,325');
      await gridValue('Reports', 'B6', '30,337');
      await gridValue('Reports', 'B8', '10,201');
      await gridValue('Reports', 'G8', '39325');
      await shot('xlsx-58-cached-pivot-reports-' + ++pass);
      await hit('return to the formulas worksheet', '.worksheet-tab[aria-label="Formula checks"]');
      await until(() => evaluate(ui('.worksheet-tab[aria-label="Formula checks"]') + '?.getAttribute("aria-selected") === "true"'),
        'reopen the calculated pivot formulas worksheet');
    },
  });
  context.passed('XLSX-P214');
};
