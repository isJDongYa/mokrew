import { checkXlsxFormulas } from './check-xlsx-scalar-functions-desktop.mjs';
import { scientificFormulaCases, scientificFormulaFixtures } from './xlsx-scientific-formula-cases.mjs';

export { scientificFormulaFixtures };
export const checkXlsxScientificFormulas = context => checkXlsxFormulas(context, {
  cases: scientificFormulaCases,
  fixtures: scientificFormulaFixtures,
});
