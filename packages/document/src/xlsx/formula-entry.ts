import { tokenizeXlsxFormula } from './formula-language.js';

export type FormulaSpan = { start: number; end: number };
type Token = FormulaSpan & { type: string; value: string; scope?: { sheet?: string; sheetEnd?: string; workbook?: string } };
type Reference = FormulaSpan & { operands: readonly Token[]; scope?: Token['scope'] };

function tokensOf(formula: string): readonly Token[] | undefined {
  if (formula === '=') return [];
  try { return tokenizeXlsxFormula(formula).filter(token => token.type !== 'eof') }
  catch { return undefined }
}

function referencesIn(tokens: readonly Token[]): Reference[] {
  const references: Reference[] = [];
  for (let index = 0; index < tokens.length; index++) {
    const start = tokens[index]!;
    const firstIndex = start.type === 'sheet' ? index + 1 : index;
    const first = tokens[firstIndex];
    if (!first || (first.type !== 'reference' && first.type !== 'axisRange')) continue;
    const next = tokens[firstIndex + 1];
    let endIndex = firstIndex;
    const operands = [first];
    if (first.type === 'reference' && next?.type === 'operator' && next.value === ':') {
      const secondIndex = tokens[firstIndex + 2]?.type === 'sheet' ? firstIndex + 3 : firstIndex + 2;
      const second = tokens[secondIndex];
      if (second?.type === 'reference') { operands.push(second); endIndex = secondIndex }
    }
    const end = tokens[endIndex]!.end;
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
  const first = operands[0]!;
  let replacement = formula.slice(span.start, span.end);
  if (first.type === 'axisRange') {
    const absolute = first.value.startsWith('$');
    const expression = formula.slice(first.start, first.end).replace(/\$?([A-Za-z]{1,3}|[1-9]\d*)/gu, (_, axis) => (absolute ? '' : '$') + axis);
    replacement = replacement.slice(0, first.start - span.start) + expression;
  } else {
    const absoluteColumn = first.value.startsWith('$');
    const absoluteRow = /\$\d/u.test(first.value);
    const nextColumn = !absoluteColumn;
    const nextRow = absoluteColumn === absoluteRow;
    for (const operand of operands.toReversed()) {
      const value = formula.slice(operand.start, operand.end).replace(/^\$?([A-Za-z]+)\$?(\d+)$/u,
        (_, column, row) => (nextColumn ? '$' : '') + column + (nextRow ? '$' : '') + row);
      replacement = replacement.slice(0, operand.start - span.start) + value + replacement.slice(operand.end - span.start);
    }
  }
  return { span, replacement };
}
