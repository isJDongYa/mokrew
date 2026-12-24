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
import { isList } from '@mokrew/contracts/field-values';
import { parseChartWorkbookAst, type ChartWorkbookAst } from '@mokrew/document/drawing/chart-workbook';
import { sheetAddress, sheetLimits } from '@mokrew/document/sheet-layout';
import { parseXlsxFormula, type FormulaExpression } from '@mokrew/document/xlsx/formula-language';

type Address = { row: number; column: number };
type Input = Readonly<{ sheet: string; left: number; right: number; top: number; bottom: number }>;
type Formula = Readonly<{ sheet: string; cell: string; inputs?: readonly Input[] }>;
type EmbeddedBook = ChartWorkbookAst & { readonly formulas?: readonly Formula[] };
const functionsWithStaticInputs = new Set([
  'ABS','AND','AVERAGE','COUNT','COUNTA','IF','IFERROR','MAX','MIN','NOT','OR','PRODUCT','ROUND','ROUNDDOWN','ROUNDUP','SUM',
]);

// Editing the embedded subset has no workbook recalculation pass. Record
// direct inputs once at import. A path to any dependent formula necessarily
// starts with an edge from one of the changed cells.
function inputs(owner: string, source: string): readonly Input[] | undefined {
  const result: Input[] = [];
  function include(sheet: unknown, a?: Address, b?: Address): boolean {
    if (!a || !b || typeof sheet !== 'string' || !sheet || /[:\[\]]/u.test(sheet)) return false;
    result.push(Object.freeze({sheet:sheet.toLowerCase(),left:Math.min(a.column,b.column),right:Math.max(a.column,b.column),
      top:Math.min(a.row,b.row),bottom:Math.max(a.row,b.row)}));
    return true;
  }
  function collect(node: FormulaExpression): boolean {
    const sheet = node.sheet ?? owner;
    switch(node.kind) {
      case 'number': case 'boolean': return true;
      case 'group': return collect(node.expression);
      case 'unary': case 'percent': return collect(node.operand);
      case 'binary': return collect(node.left) && collect(node.right);
      case 'call': return functionsWithStaticInputs.has(String(node.name).toUpperCase())
        && isList(node.arguments) && node.arguments.every(collect);
      case 'reference': {
        const point = sheetAddress(String(node.reference));
        return include(sheet,point,point);
      }
      case 'range': {
        const start = node.start, end = node.end;
        if (start.kind !== 'reference' || end.kind !== 'reference') return false;
        const name = start.sheet ?? sheet;
        if (end.sheet && end.sheet !== name) return false;
        return include(name,sheetAddress(String(start.reference)),sheetAddress(String(end.reference)));
      }
      case 'axisRange': {
        const column = node.axis === 'column';
        const a = sheetAddress(column ? node.first+'1' : 'A'+node.first);
        const b = sheetAddress(column ? node.last+'1' : 'A'+node.last);
        if (!a || !b) return false;
        if (column) b.row = sheetLimits.rows;
        else b.column = sheetLimits.columns;
        return include(sheet,a,b);
      }
      default: return false;
    }
  }
  try {
    if (collect(parseXlsxFormula(source))) return Object.freeze(result);
  } catch { /* Unresolved formulas cannot be proved independent. */ }
  return undefined;
}

export function parseEmbeddedWorkbook(bytes: Uint8Array): EmbeddedBook {
  const formulas: Formula[] = [];
  const book = parseChartWorkbookAst(bytes, (sheet,cell,text,kind) => {
    const ranges = kind === 'normal' ? inputs(sheet,text) : undefined;
    formulas.push(Object.freeze({sheet,cell,...(ranges ? {inputs:ranges} : {})}));
  });
  return formulas.length ? Object.freeze({...book,formulas:Object.freeze(formulas)}) : book;
}

export function checkWorkbookInputs(book: EmbeddedBook, changes: readonly {sheet:string;cell:string}[]) {
  if (!changes.length || !book.formulas?.length) return;
  const positions = changes.map(c=>({name:c.sheet.toLowerCase(),cell:c.cell,position:sheetAddress(c.cell)}));
  for (const formula of book.formulas) {
    const output = formula.sheet+'!'+formula.cell;
    const problem = (reason: string) => new Error('无法安全重算内嵌工作簿中的公式 '+output+'。'+reason+'，未更改工作簿或图表。');
    if (!formula.inputs) throw problem('无法确定全部依赖范围');
    for (const ref of formula.inputs) for (const {name,cell,position} of positions) {
      if (!position) throw problem('无法定位输入单元格');
      if (ref.sheet === name && position.row >= ref.top && position.row <= ref.bottom
          && position.column >= ref.left && position.column <= ref.right) throw problem('更改会影响公式引用的 '+cell);
    }
  }
}
