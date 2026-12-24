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
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { xlsxCalendarSystem, xlsxIsoDateSerial } from '../spreadsheet/dateSerial.js';
import { conditionalNumberCode } from './conditionalView.js';

import type { Cell, Scalar, XlsxReadAst } from './agentView.js';

export function scalarValue(cell: Pick<Cell,'content'>, sharedStrings: XlsxReadAst['sharedStrings']): Scalar {
  const value = cell.content;
  if (!value || value.kind === 'blank') return null;
  switch (value.kind) {
    case 'sharedString': return sharedStrings[value.index]?.text ?? null;
    case 'inlineString': return value.value?.text ?? '';
    case 'date': return value.iso;
    case 'error': return value.code;
    default: return value.value;
  }
}

type Reader = Parameters<typeof conditionalNumberCode>[0] & Pick<XlsxReadAst,'numberFormatRanges'|'sharedStrings'> & {
  workbook:import('../spreadsheet/calculationTypes.js').CalendarWorkbook;
};
type RenderSheet = Parameters<typeof conditionalNumberCode>[1] & {
  id:string;
  cellPresentations?: ReadonlyMap<string,{resolvedStyle?:{numberFormat?:{code?:string}}}>;
};
export function formattedXlsxValue(ast: Reader, sheet: RenderSheet, cell: Pick<Cell,'content'|'row'|'column'|'reference'>, value = scalarValue(cell,ast.sharedStrings), inheritedCode?:string) {
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (value === null) return '';
  const pending = ast.numberFormatRanges?.findLast(rule => rule.sheetId === sheet.id && cell.row >= rule.range.start.row
    && cell.row <= rule.range.end.row && cell.column >= rule.range.start.column && cell.column <= rule.range.end.column);
  const styleCode = conditionalNumberCode(ast,sheet,cell,value) ?? pending?.format.source ?? inheritedCode ?? sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.numberFormat?.code;
  const code = cell.content?.kind==='number' && (styleCode===undefined || /^general$/iu.test(styleCode))
    ? cell.content.preferredFormat ?? styleCode : styleCode;
  if (code===undefined || cell.content?.kind === 'error') return String(value);
  try {
    if(cell.content?.kind==='date'){
      const dateSystem=xlsxCalendarSystem(ast.workbook);
      const result=evaluateXlsxNumberFormat(xlsxIsoDateSerial(cell.content.iso,dateSystem),code,{dateSystem});
      return result.kind==='dateTime'?String(result.text):String(value);
    }
    return evaluateXlsxNumberFormat(value,code,{dateSystem:xlsxCalendarSystem(ast.workbook)}).text;
  } catch { return String(value); }
}
