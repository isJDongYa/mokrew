import { element } from './dom.js';
import { numeric, object, solidColor, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

const sides = ['top', 'right', 'bottom', 'left'] as const;
type Side = typeof sides[number];
type Border = { style: string; size: number; color: string };
export type WordTableCellBorderSource = { cell: Fields; row: Fields; last?: { cell: Fields; row: Fields } };
type Owner = {
  node: HTMLTableCellElement; row: number; column: number; source: WordTableCellBorderSource;
  edges: Partial<Record<Side, Edge>>;
};
type Edge = { owner: Owner; side: Side; first: number; last: number; segments: Segment[]; authored?: Border; uniform?: boolean };
type Segment = { from: number; to: number; before: Edge; after: Edge; border: Border | undefined };

const precedence = [
  'single', 'thick', 'double', 'dotted', 'dashed', 'dotDash', 'dotDotDash', 'triple',
  'thinThickSmallGap', 'thickThinSmallGap', 'thinThickThinSmallGap', 'thinThickMediumGap', 'thickThinMediumGap',
  'thinThickThinMediumGap', 'thinThickLargeGap', 'thickThinLargeGap', 'thinThickThinLargeGap', 'wave', 'doubleWave',
  'dashSmallGap', 'dashDotStroked', 'threeDEmboss', 'threeDEngrave', 'outset', 'inset',
];
const missing = (style: string) => !style || style === 'none';
const hiddenBorder: Border = { style: 'nil', size: 0, color: '' };

function border(value: unknown): Border | undefined {
  const fields = object(value);
  const style = stringValue(fields.style);
  return missing(style) ? undefined : { style, size: numeric(fields.size) || .5, color: solidColor(fields.color) || '#000000' };
}

function priority(style: string) {
  const index = precedence.indexOf(style);
  return index < 0 ? 0 : index;
}

// Resolve a shared edge using the property hierarchy and weight rules of Word tcBorders.
function winner(first: Border | undefined, second: Border | undefined): Border | undefined {
  if (first?.style === 'nil' || second?.style === 'nil') return hiddenBorder;
  if (!first || !second) return first ?? second;
  const weight = (candidate: Border) => {
    const order = priority(candidate.style);
    return candidate.style === 'dotted' || candidate.style === 'dashed' ? 1
      : candidate.size * 8 * (order < 3 ? order + 1 : order + 3);
  };
  const rank = weight(first) - weight(second);
  if (rank) return rank > 0 ? first : second;
  const style = priority(first.style) - priority(second.style);
  if (style) return style < 0 ? first : second;
  const brightness = (candidate: Border) => {
    const channels = candidate.color.slice(1).match(/../gu)?.map(channel => Number.parseInt(channel, 16)) || [0, 0, 0];
    const [red = 0, green = 0, blue = 0] = channels;
    return [red + 2 * green + blue, 2 * green + blue, green];
  };
  const a = brightness(first), b = brightness(second);
  for (const [index, value] of a.entries()) if (value !== b[index]) return value < b[index]! ? first : second;
  return first;
}

function edgeBorder(source: WordTableCellBorderSource, side: Side, table: Fields): Border | undefined {
  const { cell, row } = side === 'bottom' ? source.last ?? source : source;
  const inside = side === 'top' || side === 'bottom' ? 'insideHorizontal' : 'insideVertical';
  const read = (from: unknown, key: string) => border(object(object(from).borders)[key]);
  return read(cell, side) ?? border(object(cell.tableStyleBorders)[side])
    ?? read(row.rowExceptionProperties, inside) ?? read(table, inside);
}

function cssBorder(border: Border): string {
  if (border.style === 'nil') return '0 hidden';
  const style = /double|triple|thinThick|thickThin/u.test(border.style) ? 'double'
    : /dash/iu.test(border.style) ? 'dashed' : border.style === 'dotted' ? 'dotted' : 'solid';
  return border.size + 'pt ' + style + ' ' + border.color;
}

function sameBorder(first?: Border, second?: Border): boolean {
  return first?.style === second?.style && first?.size === second?.size && first?.color === second?.color;
}

function edgeFor(owner: Owner, side: Side, source: Fields, edges: Edge[]): Edge {
  const saved = owner.edges[side];
  if (saved) return saved;
  const across = side === 'top' || side === 'bottom';
  const first = across ? owner.column : owner.row;
  const edge: Edge = { owner, side, first, last: first + (across ? owner.node.colSpan : owner.node.rowSpan),
    segments: [], authored: edgeBorder(owner.source, side, source) };
  owner.edges[side] = edge;
  edges.push(edge);
  return edge;
}

export function resolveWordTableBorders(table: HTMLTableElement, source: Fields, sources: ReadonlyMap<HTMLTableCellElement, WordTableCellBorderSource>): void {
  if (numeric(source.cellSpacing) > 0 || !sources.size) return;
  const rows = Array.from(table.rows);
  const grid = rows.map(() => new Map<number, Owner>());
  for (const [row, entry] of rows.entries()) for (const node of [...entry.cells]) {
    const source = sources.get(node);
    if (!source) continue;
    const column = Number(node.dataset.wordColumn);
    if (!Number.isSafeInteger(column) || column < 0) continue;
    const owner: Owner = { node, row, column, source, edges: {} };
    for (let y = row; y < Math.min(rows.length, row + node.rowSpan); y++) {
      for (let x = column; x < column + node.colSpan; x++) grid[y]!.set(x,owner);
    }
  }
  const edges: Edge[] = [];
  const segments: Segment[] = [];
  const contact = (a: Owner | undefined, b: Owner | undefined, side: 'right' | 'bottom', at: number) => {
    if (!a || !b || a === b) return;
    const before = edgeFor(a, side, source, edges);
    const after = edgeFor(b, side === 'right' ? 'left' : 'top', source, edges);
    if (!before.authored && !after.authored) return;
    const prior = before.segments.at(-1);
    if (prior?.after === after && prior.to === at) { prior.to++; return }
    const segment = { from: at, to: at + 1, before, after, border: winner(before.authored, after.authored) };
    before.segments.push(segment);
    after.segments.push(segment);
    segments.push(segment);
  };
  for (const [row, current] of grid.entries()) for (const column of [...current.keys()].sort((a, b) => a - b)) {
    const cell = current.get(column);
    contact(cell, current.get(column + 1), 'right', row);
    contact(cell, grid[row + 1]?.get(column), 'bottom', column);
  }
  for (const edge of edges) {
    if (!edge.segments.length) continue;
    const { from, border: winning } = edge.segments[0]!;
    edge.uniform = from === edge.first && edge.segments.at(-1)?.to === edge.last
      && edge.segments.every((segment, i) => sameBorder(segment.border, winning) &&
        (!i || edge.segments[i - 1]!.to === segment.from));
    const node = edge.owner.node;
    node.style.setProperty('border-' + edge.side, edge.uniform && winning ? cssBorder(winning) : '0');
    if (edge.uniform) continue;
    for (const gap of remainingEdge(edge)) if (edge.authored && edge.authored.style !== 'nil') {
      partialBorder(edge, gap.from, gap.to, edge.authored, source, rows);
    }
  }
  for (const { from, to, border: winning, before, after } of segments) {
    if (!before.uniform && !after.uniform && winning && winning.style !== 'nil') partialBorder(before, from, to, winning, source, rows);
  }
}

function remainingEdge(edge: Edge): { from: number; to: number }[] {
  const gaps = [];
  let next = edge.first;
  for (const { from, to } of edge.segments) {
    if (from > next) gaps.push({ from: next, to: from });
    next = to;
  }
  if (next < edge.last) gaps.push({ from: next, to: edge.last });
  return gaps;
}

function partialBorder(edge: Edge, from: number, to: number, value: Border, table: Fields, rows: HTMLTableRowElement[]): void {
  const across = edge.side === 'top' || edge.side === 'bottom';
  const columns = Array.isArray(table.columnWidths) ? table.columnWidths : [];
  const track = (at: number) => across ? numeric(columns[at]) || 1 : parseFloat(rows[at]?.style.height ?? '') || 1;
  const sum = (a: number, b: number) => Array.from({ length: b - a }, (_, i) => track(a + i)).reduce((total, size) => total + size, 0);
  const whole = sum(edge.first, edge.last);
  const node = element('span');
  node.dataset.wordTableSharedBorder = edge.side;
  node.setAttribute('aria-hidden', 'true');
  Object.assign(node.style, { position: 'absolute', pointerEvents: 'none', boxSizing: 'border-box',
    [edge.side]: '0', [across ? 'left' : 'top']: sum(edge.first, from) / whole * 100 + '%',
    [across ? 'width' : 'height']: sum(from, to) / whole * 100 + '%',
    [across ? 'height' : 'width']: '0',
  });
  node.style.setProperty('border-' + edge.side, cssBorder(value));
  edge.owner.node.style.position = 'relative';
  edge.owner.node.append(node);
}
