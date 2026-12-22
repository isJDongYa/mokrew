import { editableXlsxFormula } from '@mokrew/xlsx-shared/formula-entry';
import { inspectXlsxFormula } from './formulaLanguage.js';
import { scalarFormulaContext } from './formulaResult.js';

// A normal or shared scalar formula can store an intersected range
// without an explicit operator. Only decorate the parsed range operands.
export function cellFormulaBar(source:string, kind?:string):string {
  if ((kind==='normal' || kind==='shared') && source.includes(':')) {
    const starts=new WeakMap<object,number>();
    try {
      const {expression,tokens}=inspectXlsxFormula(source,starts);
      const {ranges,intersectResult}=scalarFormulaContext(expression as Parameters<typeof scalarFormulaContext>[0]);
      if (ranges) for (const operand of [...ranges].reverse()) {
        const offset=starts.get(operand);
        if (offset!==undefined) source=source.slice(0,offset)+'@'+source.slice(offset);
      }
      if (intersectResult && ranges) {
        const start=tokens.find(token=>token.type==='identifier')?.start;
        if (start!==undefined) source=source.slice(0,start)+'@'+source.slice(start);
      }
    } catch { /* Keep unrecognized input in its original spelling. */ }
  }
  return editableXlsxFormula('='+source);
}
