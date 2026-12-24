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
import { wordValues } from './word-values.js';
import { element } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, isList, numeric, object, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';

const sides = ['top', 'right', 'bottom', 'left'] as const;
type Side = typeof sides[number];
type Border = { style: string; size: number; color: string; level: number };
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
const hiddenBorder: Border = { style: 'nil', size: 0, color: '', level: 2 };

function border(value: unknown, level: number): Border | undefined {
  const fields = object(value);
  const style = stringValue(fields.style);
  return missing(style) ? undefined : { style, level, size: numeric(fields.size) || .5, color: solidColor(fields.color) || '#000000' };
}

function priority(style: string) {
  const index = precedence.indexOf(style);
  return index < 0 ? 0 : index;
}

// Resolve a shared edge using the property hierarchy and weight rules of Word tcBorders.
function winner(first: Border | undefined, second: Border | undefined): Border | undefined {
  // Compare two cell strokes by weight only after stripping table and
  // row defaults. Those defaults are not competing cell declarations.
  if (first && second && first.level !== second.level) return first.level > second.level ? first : second;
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
  for (const [index, value] of a.entries()) if (value !== b[index]) return value < itemAt(b, index) ? first : second;
  return first;
}

function edgeBorder(source: WordTableCellBorderSource, side: Side, table: Fields, perimeter = false): Border | undefined {
  const { cell, row } = side === 'bottom' ? source.last ?? source : source;
  const key = perimeter ? side : side === 'top' || side === 'bottom' ? 'insideHorizontal' : 'insideVertical';
  const read = (from: unknown, name: string, level: number) => border(object(object(from).borders)[name], level);
  // MS-OI29500 §2.1.169. A direct none can reveal a conditional style,
  // unlike nil. The table paints its own perimeter outside spaced cells.
  return read(cell, side, 2) ?? border(object(cell.tableStyleBorders)[side], 2)
    ?? read(row.rowExceptionProperties, key, 1) ?? (perimeter ? undefined : read(table, key, 0));
}

// Keep the AST and DOM in logical order. Shared edges use physical neighbours.
function physicalColumn(table: HTMLTableElement, cell: HTMLTableCellElement, columns: number) {
  const start = Number(cell.dataset.wordColumn);
  return table.dir === 'rtl' && columns ? columns - start - cell.colSpan : start;
}

function isPerimeter(node: HTMLTableCellElement, side: Side, row: number, column: number, rows: number, columns: number) {
  return side === 'top' ? row === 0 : side === 'bottom' ? row + node.rowSpan === rows
    : side === 'left' ? column === 0 : column + node.colSpan === columns;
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

// Run after shared borders have been resolved. An interior edge belongs to
// the cell on its top/left, including when that cell spans several tracks.
function markWordTableGridlines(table: HTMLTableElement, cells: ReadonlyMap<HTMLTableCellElement, WordTableCellBorderSource>, columns: number, grid?: Map<number, Owner>[]): void {
  const stroke = (node: HTMLElement, side: Side) => {
    const style = node.style.getPropertyValue('border-' + side + '-style');
    return !!style && style !== 'none' && style !== 'hidden';
  };
  const bordered = sides.some(side => stroke(table, side)) || [...cells.keys()].some(cell =>
    sides.some(side => stroke(cell, side)) || cell.querySelector(':scope > [data-word-table-shared-border]'));
  if (!bordered) {
    table.dataset.wordBorderless = '';
    return;
  }
  const rows = Array.from(table.rows);
  for (const [index, row] of rows.entries()) {
    for (const cell of row.cells) {
      if (!cells.has(cell)) continue;
      const col = physicalColumn(table, cell, columns);
      const guides: Side[] = [];
      const owner = grid?.[index]?.get(col);
      const guide = (side: Side, outside: boolean) => {
        if (stroke(cell, side) || (outside && stroke(table, side) && cell.style.getPropertyValue('border-'+side+'-style')!=='hidden')) return;
        // A heterogeneous merged edge can be painted entirely by several
        // shorter neighbours. The merged cell's CSS border alone is then 0.
        const edge = owner?.edges[side];
        if (edge && !edge.uniform && edge.segments.some(segment => segment.border && segment.border.style !== 'nil')) return;
        guides.push(side);
      };
      if (!grid || !grid[index - 1]?.has(col)) guide('top', index === 0);
      if (!grid || !grid[index]?.has(col - 1)) guide('left', col === 0);
      guide('right', col + cell.colSpan >= columns);
      guide('bottom', index + cell.rowSpan >= rows.length);
      if (guides.length) cell.dataset.wordGridEdges = guides.join(' ');
    }
  }
}

function edgeFor(owner: Owner, side: Side, source: Fields, edges: Edge[]): Edge {
  const saved = owner.edges[side];
  if (saved) return saved;
  const across = side === 'top' || side === 'bottom';
  const first = across ? owner.column : owner.row;
  const edge: Edge = { owner, side, first, last: first + (across ? owner.node.colSpan : owner.node.rowSpan),
    segments: [], ...optionalField('authored', edgeBorder(owner.source, side, source)) };
  owner.edges[side] = edge;
  edges.push(edge);
  return edge;
}

export function resolveWordTableBorders(table: HTMLTableElement, source: Fields, sources: ReadonlyMap<HTMLTableCellElement, WordTableCellBorderSource>, editing = false): void {
  if (!sources.size) return;
  const columns = isList(source.columnWidths) ? source.columnWidths.length : 0;
  if (numeric(source.cellSpacing) > 0) {
    // Resolve both sides independently. There is no collapsed shared edge
    // across the gap, but the same style and row exceptions still apply.
    for (const [node, owner] of sources) {
      if (!(node.parentElement instanceof HTMLTableRowElement)) return;
    const row = node.parentElement.rowIndex;
      for (const side of sides) {
        const outer = isPerimeter(node, side, row, physicalColumn(table, node, columns), table.rows.length, columns);
        const stroke = edgeBorder(owner, side, source, outer);
        if (stroke) node.style.setProperty('border-' + side, cssBorder(stroke));
      }
    }
    if (editing) markWordTableGridlines(table, sources, columns);
    return;
  }
  const rows = Array.from(table.rows);
  const grid = rows.map(() => new Map<number, Owner>());
  for (const [row, entry] of rows.entries()) for (const node of [...entry.cells]) {
    const source = sources.get(node);
    if (!source) continue;
    const column = physicalColumn(table, node, columns);
    if (!Number.isSafeInteger(column) || column < 0) continue;
    const owner: Owner = { node, row, column, source, edges: {} };
    for (let y = row; y < Math.min(rows.length, row + node.rowSpan); y++) {
      for (let x = column; x < column + node.colSpan; x++) itemAt(grid, y).set(x,owner);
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
    const { from, border: winning } = itemAt(edge.segments, 0);
    edge.uniform = from === edge.first && edge.segments.at(-1)?.to === edge.last
      && edge.segments.every((segment, i) => sameBorder(segment.border, winning) &&
        (!i || itemAt(edge.segments, i - 1).to === segment.from));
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
  // Preserve the authored stroke at the same shared edge in the editor and
  // print tree. CSS border-style has neither dot-dash nor unequal double rules.
  for(const [y,row] of grid.entries())for(const [x,owner] of row) {
    if(owner.row!==y||owner.column!==x)continue;
    for(const side of sides) {
      const edge=owner.edges[side];
      // An explicit nil on the outside must suppress the inherited table
      // perimeter. A plain 0-width CSS border loses that collapse conflict.
      const direct=object(object(owner.source.cell.directCellProperties).borders)[side];
      if(!edge?.segments.length&&object(direct).style==='nil'){
        owner.node.style.setProperty('border-'+side,'0 hidden');
        continue;
      }
      if(edge?.segments.length&&!edge.uniform)continue;
      const perimeter = isPerimeter(owner.node, side, y, x, rows.length, columns);
      const outer = perimeter ? edgeBorder(owner.source, side, source, true) : undefined;
      if (outer) owner.node.style.setProperty('border-' + side, cssBorder(outer));
      const stroke = perimeter ? outer : edge?.segments[0]?.border ?? edgeBorder(owner.source, side, source);
      if(!stroke)continue;
      const prior=side==='top'?grid[y-1]?.get(x)?.edges.bottom:side==='left'?row.get(x-1)?.edges.right:undefined;
      // Chromium rounds sub-pixel collapsed borders before transforming a zoomed
      // sheet. Keep the layout stroke and repaint only the fine, authored edge.
      if(stroke.style==='single'&&stroke.size<=1&&stroke.size!==.75&&object(direct).style==='single'){
        owner.node.dataset.wordFineEdges=((owner.node.dataset.wordFineEdges??'')+' '+side).trim();
        if(prior?.uniform&&object(object(object(prior.owner.source.cell.directCellProperties).borders)[prior.side]).style==='single')continue;
        const fine=element('span'),axis=side==='top'||side==='bottom';
        fine.dataset.wordFineStroke=side;
        fine.setAttribute('aria-hidden','true');
        Object.assign(fine.style,{position:'absolute',pointerEvents:'none',zIndex:'1',backgroundColor:stroke.color,
          [side]:'-1px',[axis?'height':'width']:'1px',[axis?'left':'top']:'-.5px',[axis?'right':'bottom']:'-.5px',
          transform:(axis?'scaleY(':'scaleX(')+stroke.size*4/3+')'});
        owner.node.style.position='relative';
        owner.node.append(fine);
        continue;
      }
      if(!/^(dotDash|dotDotDash|triple|thinThick|thickThin)/u.test(stroke.style))continue;
      owner.node.style.setProperty('border-'+side+'-color','transparent');
      if(prior?.uniform)continue;
      const line=element('span'),horizontal=side==='top'||side==='bottom';
      const dash=stroke.style.startsWith('dot');
      line.dataset.wordTableLine=stroke.style;line.dataset.wordTableSide=side;
      line.setAttribute('aria-hidden','true');
      const w=Math.max(1,stroke.size*4/3);
      const weights=stroke.style==='triple'?[1,1,1]:stroke.style.startsWith('thin')?[1,2]:[2,1];
      const gap=stroke.style.endsWith('LargeGap')?3:stroke.style.endsWith('MediumGap')?2:1;
      const total=dash?w:weights.reduce((n,v)=>n+v*Math.max(1,w/2),0)+(weights.length-1)*gap;
      const offset=-(total+w)/2+'px';
      Object.assign(line.style,{position:'absolute',pointerEvents:'none',zIndex:'1',color:stroke.color,
        [side]:offset,[horizontal?'height':'width']:total+'px',[horizontal?'left':'top']:-w/2+'px',
        [horizontal?'right':'bottom']:-w/2+'px'});
      if(dash){
        line.style.background='repeating-linear-gradient(to '+(horizontal?'right':'bottom')+
          ',currentColor 0 5px,transparent 5px 7px,currentColor 7px 8px,transparent 8px 10px'+
          (stroke.style==='dotDotDash'?',currentColor 10px 11px,transparent 11px 13px':'')+')';
      }else{
        const axis=horizontal?'column':'row';
        // A shared border is painted by the preceding node. Find which
        // side of its stroke faces the interior of a compound frame.
        const offset=horizontal?grid[y+owner.node.rowSpan]?.get(x):row.get(x+owner.node.colSpan);
        const corner=(cell:Owner|undefined)=>cell&&
          (horizontal?['left','right']:['top','bottom']).some(k=>sameBorder(stroke,border(object(object(cell.source.cell.directCellProperties).borders)[k], 2)));
        const reverse=(side==='right'||side==='bottom')&&(corner(owner)||!corner(offset));
        Object.assign(line.style,{display:'flex',gap:gap+'px',flexDirection:axis+(reverse?'-reverse':'')});
        const crosses=(cell:Owner|undefined,k:string)=>cell&&
          sameBorder(stroke,border(object(object(cell.source.cell.directCellProperties).borders)[k], 2));
        let inset=0;
        for(const weight of weights){
          const layer=element('i');
          layer.style.cssText='background:currentColor;flex:'+weight;
          // Extend each rule only to its matching corner, preserving the
          // clear gap between the inner and outer strokes of the frame.
          for(const k of horizontal?['left','right']:['top','bottom']){
            const own=crosses(owner,k);
            if(own||crosses(offset,k)){
              layer.style.setProperty('margin-'+k,(inset-total/2+(own?0:w/2))+'px');
            }
          }
          inset+=weight*Math.max(1,w/2)+gap;
          line.append(layer);
        }
      }
      owner.node.style.position='relative';
      owner.node.append(line);
    }
  }
  if (editing) markWordTableGridlines(table, sources, columns, grid);
}

function remainingEdge(edge: Edge): { from: number; to: number }[] {
  const gaps: { from: number; to: number }[] = [];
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
  const columns = wordValues(table.columnWidths);
  const track = (at: number) => across ? numeric(columns[table.bidiVisual ? columns.length - at - 1 : at]) || 1 : parseFloat(rows[at]?.style.height ?? '') || 1;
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
