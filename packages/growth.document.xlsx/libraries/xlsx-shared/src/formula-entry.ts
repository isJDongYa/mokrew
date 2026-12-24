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
import { tokenizeXlsxFormula, xlsxLocalNameTokens } from '@mokrew/document/xlsx/formula-language';

export type FormulaSpan = { start: number; end: number };
type Token = FormulaSpan & {
  type: string; value: string; scope?: { sheet?: string; sheetEnd?: string; workbook?: string };
  selector?: { sections: readonly string[]; firstColumn?: string; lastColumn?: string };
};
type Reference = FormulaSpan & { operands: readonly [Token,...Token[]]; scope?: Token['scope'] };

function tokensOf(formula: string): readonly Token[] | undefined {
  if (formula === '=') return [];
  try { return tokenizeXlsxFormula(formula).filter(token => token.type !== 'eof') }
  catch { return undefined }
}

/** Render storage-only markers without touching literals or quoted sheet names. */
export function editableXlsxFormula(source:string):string {
  if (!source.includes('[#This Row]') && !/_(?:xl(?:fn|pm|eta)|wpsfn)\./iu.test(source)) return source;
  const tokens = tokensOf(source);
  if (!tokens) return source;
  const edits: {start:number;end:number;value:string}[] = [];
  const localNames=/_xlpm\./iu.test(source) ? new Set(xlsxLocalNameTokens(source).map(t=>t.start)) : undefined;
  const calls:string[]=[];
  tokens.forEach((token,index)=>{
    const previous = tokens[index-1];
    if (token.type==='operator' && token.value==='(') {
      calls.push(previous?.type==='identifier'?previous.value.toUpperCase().replace(/^_XLFN\./u,''):'');
    } else if (token.type==='operator' && token.value===')') calls.pop();
    if (token.type==='structured' && token.selector?.sections[0]==='thisRow') {
      const {firstColumn,lastColumn}=token.selector;
      const prefix='[[#This Row],';
      if (token.value==='[#This Row]') edits.push({...token,value:'[@]'});
      else if (token.value.startsWith(prefix)) {
        const bounds=firstColumn && !lastColumn && /^[\p{L}\p{N}_.]+$/u.test(firstColumn)
          ? firstColumn : token.value.slice(prefix.length,-1);
        edits.push({...token,value:'[@'+bounds+']'});
      }
      return;
    }
    if (token.type!=='identifier' || previous?.type==='sheet') return;
    const name = token.value;
    if (/^_xlpm\./iu.test(name) && localNames?.has(token.start)
        || /^_xleta\./iu.test(name) && calls.some(fn=>['GROUPBY','PIVOTBY','BYROW','BYCOL','MAP','REDUCE','SCAN'].includes(fn))) {
      edits.push({...token,value:name.replace(/^_xl(?:pm|eta)\./iu,'')});
      return;
    }
    const open=tokens[index+1];
    if (open?.value!=='(' || !/^_(?:xlfn|wpsfn)\./iu.test(name)) return;
    const logical=name.replace(/^_(?:xlfn|wpsfn)\.(?:_xlws\.)?/iu,'');
    if (/^(?:ANCHORARRAY|SINGLE)$/iu.test(logical)) {
      const ref=index+(tokens[index+2]?.type==='sheet'?3:2);
      const spill=logical.toUpperCase()==='ANCHORARRAY';
      let end=ref;
      // @ can intersect a rectangular operand. A spill still needs one anchor.
      if (!spill && tokens[ref+1]?.value===':') {
        const tail=ref+(tokens[ref+2]?.type==='sheet'?3:2);
        if (tokens[tail]?.type==='reference') end=tail;
      }
      const close=tokens[end+1];
      if (tokens[ref]?.type==='reference' && close?.value===')') {
        edits.push({start:token.start,end:open.end,value:spill?'':'@'}, {...close,value:spill?'#':''});
        return;
      }
    }
    edits.push({...token,value:logical});
  });
  for (const edit of edits.reverse()) source=source.slice(0,edit.start)+edit.value+source.slice(edit.end);
  return source;
}

function referencesIn(tokens: readonly Token[]): Reference[] {
  const references: Reference[] = [];
  for (let index = 0; index < tokens.length; index++) {
    const start = tokens[index];
    if (!start) continue;
    const firstIndex = start.type === 'sheet' ? index + 1 : index;
    const first = tokens[firstIndex];
    if (!first || (first.type !== 'reference' && first.type !== 'axisRange')) continue;
    const next = tokens[firstIndex + 1];
    let endIndex = firstIndex;
    const operands: [Token,...Token[]] = [first];
    let end = first.end;
    if (first.type === 'reference' && next?.type === 'operator' && next.value === ':') {
      const secondIndex = tokens[firstIndex + 2]?.type === 'sheet' ? firstIndex + 3 : firstIndex + 2;
      const second = tokens[secondIndex];
      if (second?.type === 'reference') { operands.push(second); endIndex = secondIndex; end = second.end }
    }
    references.push({ start: start.start, end, operands, scope: start.scope });
    index = endIndex;
  }
  return references;
}

function referenceAt(tokens: readonly Token[], span: FormulaSpan): Reference | undefined {
  return referencesIn(tokens).find(reference => span.start >= reference.start && span.end <= reference.end);
}

export function xlsxFormulaReferences(formula: string) {
  if (!formula.startsWith('=')) return [];
  return referencesIn(tokensOf(formula) ?? []).map(({start,end,operands,scope})=>({
    start,end,scope,reference:operands.map(operand=>operand.value).join(':').replaceAll('$',''),
  }));
}

export function xlsxFormulaPointSpan(formula: string, start: number, end: number): FormulaSpan | undefined {
  if (!formula.startsWith('=') || start < 1) return undefined;
  const tokens = tokensOf(formula);
  if (!tokens) return undefined;
  const reference = referenceAt(tokens, { start, end });
  if (reference) return { start: reference.start, end: reference.end };
  if (start < end) return { start, end };
  if (tokens.some(token => token.start < start && start < token.end)) return undefined;
  const previous = tokens.findLast(token => token.end <= start);
  if (!previous || previous.type === 'operator' && /^(?:[=+\-*/^<>&(:,;{@]|<=|>=|<>)$/u.test(previous.value)) return { start, end };
  return undefined;
}

export function cycleXlsxFormulaReference(formula: string, start: number, end: number): { span: FormulaSpan; replacement: string } | undefined {
  if (!formula.startsWith('=')) return undefined;
  const tokens = tokensOf(formula);
  if (!tokens) return undefined;
  const reference = referenceAt(tokens, { start, end });
  if (!reference) return undefined;
  const { operands, ...span } = reference;
  const first = operands[0];
  let replacement = formula.slice(span.start, span.end);
  if (first.type === 'axisRange') {
    const absolute = first.value.startsWith('$');
    const expression = formula.slice(first.start, first.end).replace(/\$?([A-Za-z]{1,3}|[1-9]\d*)/gu, (_, axis: string) => (absolute ? '' : '$') + axis);
    replacement = replacement.slice(0, first.start - span.start) + expression;
  } else {
    const absoluteColumn = first.value.startsWith('$');
    const absoluteRow = /\$\d/u.test(first.value);
    const nextColumn = !absoluteColumn;
    const nextRow = absoluteColumn === absoluteRow;
    for (const operand of operands.toReversed()) {
      const value = formula.slice(operand.start, operand.end).replace(/^\$?([A-Za-z]+)\$?(\d+)$/u,
        (_, column: string, row: string) => (nextColumn ? '$' : '') + column + (nextRow ? '$' : '') + row);
      replacement = replacement.slice(0, operand.start - span.start) + value + replacement.slice(operand.end - span.start);
    }
  }
  return { span, replacement };
}
