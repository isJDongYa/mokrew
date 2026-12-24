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
import { scientificFormulaCases, scientificFormulaFixtures } from './xlsx-scientific-formula-cases.mjs';

export { scientificFormulaFixtures };
export const checkXlsxScientificFormulas = context => checkXlsxFormulas(context, {
  cases: scientificFormulaCases,
  fixtures: scientificFormulaFixtures,
});
