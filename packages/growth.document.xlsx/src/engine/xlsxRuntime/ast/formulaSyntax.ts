import { inspectXlsxFormula, xlsxFormulaDiagnostic } from '../spreadsheet/formulaLanguage.js';

type FormulaSyntax = Readonly<{
  source:string;
  syntax?:ReturnType<typeof inspectXlsxFormula>;
  issue?:ReturnType<typeof xlsxFormulaDiagnostic>;
}>;

// Only inspected cells retain syntax. A replacement cell or translated
// shared-formula source cannot reuse tokens from an earlier revision.
const inspected = new WeakMap<object,FormulaSyntax>();

export function readXlsxCellFormulaSyntax(cell: object, source: string): FormulaSyntax {
  const cached = inspected.get(cell);
  if (cached?.source === source) return cached;
  let result: FormulaSyntax;
  try {
    result = Object.freeze({ source, syntax: inspectXlsxFormula(source) });
  } catch (error) {
    result = Object.freeze({ source, issue: xlsxFormulaDiagnostic(source, error as Record<string, unknown>) });
  }
  inspected.set(cell, result);
  return result;
}
