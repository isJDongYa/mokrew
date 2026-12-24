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
import { itemAt } from '@mokrew/contracts/field-values';
import { editableXlsxFormula } from '@mokrew/xlsx-shared/formula-entry';
import { xlsxLocalNameTokens, xlsxStoredFormulaText } from '../spreadsheet/formulaLanguage.js';
import { futureFunctionNamespaces } from '../spreadsheet/futureFunctionCatalog.js';

// Office functions used by local files outside the older MS-XLSX token list.
// Qualify newly authored tokens only. Existing workbook spellings stay intact.
const authoredNamespaces = new Map(futureFunctionNamespaces);
for (const name of ['XMATCH','IMAGE','ENTITY','TRANSLATE','DETECTLANGUAGE','FORMATNUMBER','LONGTEXT']) authoredNamespaces.set(name,'_xlfn.');

// MS-XLSX §2.2.2 distinguishes parameter names. Desktop receivers write
// _xlpm. on both declaration and use. Supply it only for authored cells.
export function qualifyLocalParameters(source:string):string {
  const tokens=xlsxLocalNameTokens(source);
  for(let i=tokens.length-1;i>=0;i--){
    const token=itemAt(tokens, i);
    if(!/^_xlpm\./iu.test(token.value))
      source=source.slice(0,token.start)+'_xlpm.'+source.slice(token.start);
  }
  return source;
}

export function storedCellFormula(source: string, prior?: string): string {
  const qualified = qualifyLocalParameters(source);
  if (source !== qualified || /_xlpm\./iu.test(source)) {
    // Confirming an imported formula without changing its displayed text
    // does not authorize changing its parameter or function spelling.
    if (prior && (source === prior || '=' + source === editableXlsxFormula('=' + prior))) return prior;
  }
  return xlsxStoredFormulaText(qualified, authoredNamespaces);
}
