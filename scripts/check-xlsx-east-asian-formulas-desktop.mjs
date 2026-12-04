import { checkXlsxFormulas } from './check-xlsx-scalar-functions-desktop.mjs';
import { eastAsianCaseFamily, eastAsianFormulaFixtures } from './xlsx-east-asian-formula-cases.mjs';

export { eastAsianFormulaFixtures };
export const checkXlsxEastAsianFormulas = context => checkXlsxFormulas(context, { cases: eastAsianCaseFamily, fixtures: eastAsianFormulaFixtures });
