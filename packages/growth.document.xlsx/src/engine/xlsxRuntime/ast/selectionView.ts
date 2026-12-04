import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';

type Range = NonNullable<ReturnType<typeof sheetRange>>;
type Value = { row: number; column: number; occupied?: boolean; formula?: string; textKind?: string; value?: unknown; rawValue?: unknown };
type Row = { index: number; cells: Value[] };
type Axis = { size(index: number): number; at(distance: number): number; offset(index: number): number };

export function selectionRanges(value: unknown): Range[] {
  if (!Array.isArray(value) || !value.length || value.length > 64) throw new RangeError('Invalid spreadsheet selection');
  return value.map(ref => {
    const range = typeof ref === 'string' ? sheetRange(ref) : undefined;
    if (!range || range.sheet !== undefined) throw new RangeError('Invalid spreadsheet selection range');
    return range;
  });
}

export function summarizeXlsxSelection(rows: readonly Row[], request: DocumentFields) {
  const ranges = selectionRanges(request.ranges);
  const first = Math.min(...ranges.map(range => range.start.row));
  const last = Math.max(...ranges.map(range => range.end.row));
  let count = 0;
  let numeric = 0;
  let sum = 0;
  let correction = 0;
  for (const row of rows) {
    if (row.index < first) continue;
    if (row.index > last) break;
    const relevant = ranges.filter(range => row.index >= range.start.row && row.index <= range.end.row);
    if (!relevant.length) continue;
    for (const cell of row.cells) {
      if (!cell.occupied && cell.formula === undefined && (cell.value === undefined || cell.value === '')) continue;
      if (!relevant.some(range => cell.column >= range.start.column && cell.column <= range.end.column)) continue;
      count++;
      const raw = cell.rawValue;
      const value = typeof raw === 'number' ? raw : cell.textKind === 'number' && typeof raw === 'string' && raw.length ? Number(raw) : NaN;
      if (!Number.isFinite(value)) continue;
      numeric++;
      // Neumaier compensated summation avoids losing cents to a larger running total.
      const next = sum + value;
      correction += Math.abs(sum) >= Math.abs(value) ? (sum - next) + value : (value - next) + sum;
      sum = next;
    }
  }
  const total = sum + correction;
  return { count, numeric, sum: Number.isFinite(total) ? total : undefined,
    average: numeric && Number.isFinite(total) ? total / numeric : undefined };
}

function copyAxis(axis: Axis, start: number, end: number, includeHidden: boolean, limit: number): number[] {
  const selected: number[] = [];
  for (let index = start; index <= end;) {
    if (includeHidden || axis.size(index) > 0) {
      selected.push(index++);
      if (selected.length > limit) throw new RangeError('Spreadsheet selection is too large to copy');
    } else {
      const next = axis.at(axis.offset(index));
      if (next <= index || axis.size(next) === 0) break;
      index = next;
    }
  }
  return selected;
}

function tsvValue(value: unknown): string {
  if (typeof value !== 'string' && typeof value !== 'number' && typeof value !== 'boolean') return '';
  const text = String(value);
  return /["\t\n\r]/u.test(text) ? '"' + text.replace(/"/gu, '""') + '"' : text;
}

export function copyXlsxSelection(rows: ReadonlyMap<number, Row>, axes: { rows: Axis; columns: Axis }, request: DocumentFields) {
  const [range, ...remaining] = selectionRanges(request.ranges);
  if (!range || remaining.length) throw new RangeError('Copy requires one continuous spreadsheet selection');
  const limit = 200_000;
  const columns = copyAxis(axes.columns, range.start.column, range.end.column, request.includeHidden === true, limit);
  if (!columns.length) return { text: '' };
  const indexes = copyAxis(axes.rows, range.start.row, range.end.row, request.includeHidden === true, Math.floor(limit / columns.length));
  let length = 0;
  const lines = indexes.map(index => {
    const row = rows.get(index);
    const values = new Map(row?.cells.map(cell => [cell.column, tsvValue(cell.value)]));
    const line = columns.map(column => values.get(column) ?? '').join('\t');
    length += line.length + 1;
    if (length > 4_000_000) throw new RangeError('Spreadsheet clipboard text exceeds the size limit');
    return line;
  });
  return { text: lines.join('\n') };
}

type Edit = { kind: 'sheet.setCell'; sheet: string; cell: string; value: string | number };

export function planXlsxSelectionEdit(rows: ReadonlyMap<number, Row>, request: DocumentFields): { commands: Edit[] } {
  const ranges = selectionRanges(request.ranges);
  const operation = request.operation;
  if (operation !== 'to-number' && operation !== 'to-text' && operation !== 'insert-text') throw new Error('Unknown spreadsheet selection operation');
  const sheet = request.sheet;
  if (typeof sheet !== 'string') throw new Error('Unknown worksheet');
  const commands: Edit[] = [];
  const add = (row: number, column: number, value: Edit['value']) => {
    if (commands.length >= 1_000) throw new RangeError('Spreadsheet selection edit is limited to 1,000 changed cells');
    commands.push({kind:'sheet.setCell',sheet,cell:sheetColumn(column)+row,value});
  };
  if (operation === 'insert-text') {
    const text = request.text;
    if (typeof text !== 'string' || text.length === 0 || text.length > 32767) throw new RangeError('Invalid cell text');
    const placement = request.placement;
    if (!['replace','prepend','append'].includes(String(placement))) throw new Error('Unknown insertion placement');
    const visited = new Set<string>();
    for (const range of ranges) {
      const size = (range.end.row - range.start.row+1)*(range.end.column-range.start.column+1);
      if (size > 1_000) throw new RangeError('Spreadsheet selection edit is limited to 1,000 cells');
      for (let row=range.start.row;row<=range.end.row;row++) {
        const values = new Map(rows.get(row)?.cells.map(cell=>[cell.column,cell]));
        for (let column=range.start.column;column<=range.end.column;column++) {
          const id = row+':'+column;
          if (visited.has(id)) continue;
          visited.add(id);
          const cell = values.get(column);
          if (placement !== 'replace' && cell?.formula) continue;
          const previous = typeof cell?.value === 'string' || typeof cell?.value === 'number' ? String(cell.value) : '';
          const next = placement === 'append' ? previous+text : placement === 'prepend' ? text+previous : text;
          if (next.length > 32767) throw new RangeError('Resulting cell text is too long');
          if (next !== previous || cell?.textKind !== 'text') add(row,column,next);
        }
      }
    }
    return {commands};
  }
  const first = Math.min(...ranges.map(range=>range.start.row));
  const last = Math.max(...ranges.map(range=>range.end.row));
  for (const [index, row] of rows) {
    if (index < first) continue;
    if (index > last) break;
    const matches = ranges.filter(range=>index>=range.start.row && index<=range.end.row);
    if (!matches.length) continue;
    for (const cell of row.cells) {
      if (cell.formula || !matches.some(range=>cell.column>=range.start.column && cell.column<=range.end.column)) continue;
      if (operation === 'to-number' && cell.textKind === 'text' && typeof cell.value === 'string') {
        const textValue = cell.value.trim();
        const grouped = /^[+-]?\d{1,3}(,\d{3})+(?:\.\d+)?$/u.test(textValue);
        const lexical = grouped ? textValue.replaceAll(',','') : textValue;
        if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(lexical)) continue;
        const parsed = Number(lexical);
        if (Number.isFinite(parsed)) add(index,cell.column,parsed);
      }
      if (operation === 'to-text' && (cell.textKind === 'number' || cell.textKind === 'date')
          && (typeof cell.value === 'number' || typeof cell.value === 'string')) {
        add(index,cell.column,String(cell.value));
      }
    }
  }
  return {commands};
}
