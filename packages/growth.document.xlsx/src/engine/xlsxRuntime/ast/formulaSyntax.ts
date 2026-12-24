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
    result = Object.freeze({ source, issue: xlsxFormulaDiagnostic(source, error) });
  }
  inspected.set(cell, result);
  return result;
}
