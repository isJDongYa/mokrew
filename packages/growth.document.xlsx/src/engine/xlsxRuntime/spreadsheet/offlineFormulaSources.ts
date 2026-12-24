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
import { parseXlsxFormula, visitXlsxFormula } from '@mokrew/document/xlsx/formula-language';

export const offlineProviderFunctions = new Set([
  'CALL','REGISTER.ID','TRANSLATE','DETECTLANGUAGE','PQSOURCE','QUERYSTRING','PY','PYTHON_STR','PYTHON_TYPE','PYTHON_TYPENAME',
  'DDE','RTD','IMAGE','WEBSERVICE','STOCKHISTORY','CUBEKPIMEMBER','CUBEMEMBER','CUBEMEMBERPROPERTY','CUBERANKEDMEMBER',
  'CUBESET','CUBESETCOUNT','CUBEVALUE',
]);

type SourceNode = {kind:string;name?:string;workbook?:string;sheet?:string};

export function offlineFormulaSources(formula: string): string[] {
  if (!/\[|\b(?:CALL|REGISTER\.ID|TRANSLATE|DETECTLANGUAGE|PQSOURCE|QUERYSTRING|PY(?:THON_\w+)?|DDE|RTD|IMAGE|WEBSERVICE|STOCKHISTORY|CUBE[A-Z]+)\s*\(/iu.test(formula)) return [];
  const sources = new Set<string>();
  try {
    const expression = parseXlsxFormula(formula);
    visitXlsxFormula(expression,(node:SourceNode) => {
      if (node.workbook !== undefined) {
        sources.add('['+node.workbook+']'+(node.sheet ?? ''));
      } else if (node.kind==='call' && node.name && offlineProviderFunctions.has(node.name)) sources.add(node.name);
      return true;
    });
  } catch { return [] }
  return [...sources];
}
