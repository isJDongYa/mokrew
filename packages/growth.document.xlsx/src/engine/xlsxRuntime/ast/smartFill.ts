import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';

type GridCell = { column: number; value?: unknown; occupied?: boolean; formula?: string };
type Pattern = (inputs: readonly string[]) => string | undefined;
type CandidateRow = { row: number; inputs: string[]; example?: string };
const transformations = [
  (value: string) => value.trim(),
  (value: string) => value.trim().toLocaleUpperCase(),
  (value: string) => value.trim().toLocaleLowerCase(),
];
const separators = [/\s+/u, /-/u, /_/u, /\//u, /,/u, /@/u, /[()]/u, /\./u];
function empty(status: string) { return { status, proposals: [] } }

export function previewXlsxSmartFill(byIndex: ReadonlyMap<number, { cells: readonly GridCell[] }>,
  usable: (row: number, column: number) => boolean, request: DocumentFields) {
  const range = typeof request.range === 'string' ? sheetRange(request.range) : undefined;
  if (!range || range.sheet || range.start.column !== range.end.column || range.start.column < 2
    || range.end.row <= range.start.row || range.end.row - range.start.row >= 1_000) return empty('selection');
  const column = range.start.column;
  const columns = Math.min(3,column-1);
  const rows: CandidateRow[] = [];
  for (let row = range.start.row; row <= range.end.row; row++) {
    const existing = byIndex.get(row)?.cells ?? [];
    const inputs = Array.from({ length: columns },(_,index) => String(existing
      .find(cell => cell.column === column-columns+index)?.value ?? '').slice(0,4_096));
    const target = existing.find(cell => cell.column === column);
    if (!inputs.some(Boolean) || target?.formula) continue;
    const example = target?.occupied || target?.value !== undefined && target.value !== ''
      ? String(target.value ?? '') : undefined;
    if (example || example === undefined && usable(row,column)) rows.push({row,inputs,example});
  }
  const examples = rows.filter((row): row is CandidateRow & { example: string } => row.example !== undefined);
  const blanks = rows.filter(row => row.example === undefined);
  if (!examples.length) return empty('examples');
  if (!blanks.length) return empty('blank');
  const fragments: Pattern[] = [];
  const wholeCells: Pattern[][] = [];
  for (let index = 0; index < columns; index++) {
    const full = transformations.map(transform => (inputs: readonly string[]) => transform(inputs[index]!));
    wholeCells.push(full);
    fragments.push(...full);
    for (const separator of separators) {
      for (const transform of transformations) {
        const parts = (inputs: readonly string[]) => transform(inputs[index]!).split(separator).map(value => value.trim());
        fragments.push(inputs => { const values = parts(inputs); return values.length > 1 ? values[0] : undefined });
        fragments.push(inputs => { const values = parts(inputs); return values.length > 1 ? values.at(-1) : undefined });
      }
    }
  }
  const first = examples[0]!;
  for (const [index,family] of wholeCells.entries()) {
    for (const left of family) for (const [second,alternate] of wholeCells.entries()) {
      if (index === second) continue;
      for (const right of alternate) {
        const a = left(first.inputs), b = right(first.inputs);
        if (!a || !b || a.length+b.length > first.example.length || !first.example.startsWith(a) || !first.example.endsWith(b)) continue;
        const between = first.example.slice(a.length,first.example.length-b.length);
        if (between.length > 12) continue;
        fragments.push(inputs => {
          const first = left(inputs), last = right(inputs);
          return first && last ? first+between+last : undefined;
        });
      }
    }
  }
  let best: string[] | undefined;
  for (const candidate of fragments) {
    if (!examples.every(({inputs,example})=>candidate(inputs) === example)) continue;
    const predicted = blanks.map(({inputs})=>candidate(inputs));
    if (!predicted.every((value): value is string => typeof value === 'string' && value.length > 0)) continue;
    if (best && predicted.some((value,index)=>value !== best![index])) return empty('ambiguous');
    best = predicted;
  }
  if (!best) return empty('pattern');
  return { status: 'ready', examples: examples.length,
    proposals: blanks.map(({row},index)=>({ cell:sheetColumn(column)+row, value:best![index] })) };
}
