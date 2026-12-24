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
import { numeric, object, records } from '@mokrew/contracts/field-values';
// Resolve once per table. Keep authored edges on their original cells. The
// drawing code sees one winner per visible, physical grid segment.
type Fields = Record<string, unknown>;
const stringValue = (v: unknown) => typeof v === 'string' ? v : '';
type Side = 'left' | 'right' | 'top' | 'bottom' | 'diagonalDown' | 'diagonalUp';
type PositionedCell = { row: number; col: number; lastRow: number; lastCol: number; style: Fields[] };
const implicitGrid = Object.freeze({ kind: 'solid', color: '#CCD8E1', width: .75 });
const dashes: Record<string, number[]> = {
  dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};


export function pptxLineDash(line: Fields) {
  const pattern = records(line.dashPattern);
  return pattern.length ? pattern.flatMap(item => [numeric(item.dash) / 100, numeric(item.gap) / 100]) : dashes[stringValue(line.dash)];
}
export function resolvePptxTable(base: Fields, slide: Fields, table: Fields, inheritedFill: Fields = {}) {
  const options = object(base.tableStyles);
  const themes = object(options.themes);
  const theme = object(themes[stringValue(slide.tableStyleThemeKey ?? object(slide.theme).partPath)] ?? themes.default);
  const styleId = stringValue(table.styleId ?? options.defaultId).toUpperCase();
  const definition = table.inlineTableStyle ?? theme[styleId];
  const style = object(definition);
  const useFallback = definition === undefined;
  const rows = records(table.rows);
  const cols = records(table.columns);
  const grid = rows.map(row => records(row.cells));
  const owners: (PositionedCell | undefined)[][] = grid.map(() => Array.from({ length: cols.length }));
  const positions: PositionedCell[] = [];
  const rtl = table.rightToLeft === true;
  const firstRow = table.firstRow === true;
  const lastRow = table.lastRow === true;
  const firstCol = table.firstColumn === true;
  const lastCol = table.lastColumn === true;
  const frame = object(table.bounds ?? table.transform);
  const width = Math.max(1, numeric(frame.width) || cols.reduce((sum, column) => sum + numeric(column.width), 0));
  const height = Math.max(1, numeric(frame.height) || rows.reduce((sum, row) => sum + numeric(row.height), 0));
  let xs = offsets(cols.map(column => numeric(column.width)), width);
  let ys = offsets(rows.map(row => numeric(row.height)), height);
  const columnOffset = (column: number) => xs[column] ?? width;
  const y = (row: number) => ys[row] ?? height;
  const x = (column: number) => rtl ? width - columnOffset(column) : columnOffset(column);
  const chooseFill = (paint: Fields) => paint.kind === 'group' ? inheritedFill : paint;
  const tableFill = chooseFill(object(table.tableFill ?? object(style.tblBg).fill));

  for (const [row, cells] of grid.entries()) {
    for (const [col, cell] of cells.entries()) {
      if (cell.horizontalMerge || cell.verticalMerge) continue;
      const endRow = Math.min(rows.length - 1, row + Math.max(1, numeric(cell.rowSpan)) - 1);
      const endCol = Math.min(cols.length - 1, col + Math.max(1, numeric(cell.columnSpan)) - 1);
      const top = firstRow && row === 0;
      const bottom = lastRow && endRow === rows.length - 1;
      const first = firstCol && col === 0;
      const last = lastCol && endCol === cols.length - 1;
      const left = rtl ? last : first;
      const right = rtl ? first : last;
      const layers = ['wholeTbl'];
      // Office applies row bands before column bands, then physical right/left
      // edge columns, the bottom row and its corners, and finally the top row.
      if (table.bandedRows && !top && !bottom) layers.push((row - Number(firstRow)) % 2 === 0 ? 'band1H' : 'band2H');
      if (table.bandedColumns && !first && !last) layers.push((col - Number(firstCol)) % 2 === 0 ? 'band1V' : 'band2V');
      if (right) layers.push(rtl ? 'firstCol' : 'lastCol');
      if (left) layers.push(rtl ? 'lastCol' : 'firstCol');
      if (bottom) {
        layers.push('lastRow');
        if (right) layers.push('seCell');
        if (left) layers.push('swCell');
      }
      if (top) {
        layers.push('firstRow');
        if (right) layers.push('neCell');
        if (left) layers.push('nwCell');
      }
      const origin = { row, col, lastRow: endRow, lastCol: endCol, style: layers.map(name => object(style[name])) };
      positions.push(origin);
      for (let r = row; r <= endRow; r++) {
        const line = owners[r];
        if (line) for (let c = col; c <= endCol; c++) line[c] = origin;
      }
    }
  }


  function cellAppearance(row: number, col: number) {
    const origin = owners[row]?.[col];
    const layers = origin?.style ?? [];
    const fill = chooseFill(object(grid[row]?.[col]?.fill ?? layers.findLast(layer => layer.fill)?.fill));
    const fallback = !fill.kind && useFallback && !tableFill.kind && (firstRow && row === 0 || table.bandedRows && row % 2);
    return { fill: fallback ? { kind: 'solid', color: '#eaf0f7' } : fill,
      text: layers.reduce<Fields>((text, layer) => ({ ...text, ...object(layer.text) }), {}),
      width: origin ? Math.max(1, columnOffset(origin.lastCol + 1) - columnOffset(col)) : 1,
      height: origin ? Math.max(1, y(origin.lastRow + 1) - y(row)) : 1 };
  }

  const border = (row: number, col: number, side: Side, outer: boolean) => {
    const owner = owners[row]?.[col];
    if (!owner) return;
    const authored = object(grid[row]?.[col]?.borders)[side];
    if (authored) return { line: object(authored), direct: true };
    const inner = !outer && (side === 'left' || side === 'right' ? 'insideV' : side === 'top' || side === 'bottom' ? 'insideH' : '');
    for (let index = owner.style.length - 1; index >= 0; index--) {
      const edges = object(owner.style[index]?.borders);
      const line = index === 0 && inner ? edges[inner] : edges[side];
      if (line) return { line: object(line), direct: false };
    }
    if (useFallback && side !== 'diagonalDown' && side !== 'diagonalUp') return { line: implicitGrid, direct: false };
    return undefined;
  };


  function visitEdges(stroke: (position: () => [number, number, number, number], line: Fields | undefined, segment: string) => void) {
    for (let r = 0; r <= rows.length; r++) {
      for (let c = 0; c < cols.length; c++) {
        if (r > 0 && r < rows.length && owners[r - 1]?.[c] === owners[r]?.[c]) continue;
        const outer = r === 0 || r === rows.length;
        const line = preferBorder(border(r - 1, c, 'bottom', outer), border(r, c, 'top', outer));
        stroke(() => [x(c), y(r), x(c + 1), y(r)], line, `h:${r}:${c}`);
      }
    }
    for (let c = 0; c <= cols.length; c++) {
      for (let r = 0; r < rows.length; r++) {
        if (c > 0 && c < cols.length && owners[r]?.[c - 1] === owners[r]?.[c]) continue;
        const outer = c === 0 || c === cols.length;
        const line = preferBorder(border(r, c - 1, rtl ? 'left' : 'right', outer), border(r, c, rtl ? 'right' : 'left', outer));
        stroke(() => [x(c), y(r), x(c), y(r + 1)], line, `v:${r}:${c}`);
      }
    }
    for (const { row, col, lastRow, lastCol } of positions) {
      const left = () => Math.min(x(col), x(lastCol + 1));
      const right = () => Math.max(x(col), x(lastCol + 1));
      stroke(() => [left(), y(row), right(), y(lastRow + 1)], border(row, col, 'diagonalDown', false)?.line, `diag-down:${row}:${col}`);
      stroke(() => [left(), y(lastRow + 1), right(), y(row)], border(row, col, 'diagonalUp', false)?.line, `diag-up:${row}:${col}`);
    }
  }
  return { rtl, width, height, chooseFill, tableFill, cellAppearance, visitEdges,
    setTracks(widths: number[], heights: number[]) {
      xs = offsets(widths, width);
      ys = offsets(heights, height);
    },
  };
}

function offsets(sizes: number[], viewExtent: number): number[] {
  const extent = sizes.reduce((sum, size) => sum + size, 0);
  if (!extent) return Array.from({ length: sizes.length + 1 }, (_, index) => index * viewExtent / (sizes.length || 1));
  let total = 0;
  return [0, ...sizes.map(size => (total += size) / extent * viewExtent)];
}

function preferBorder(first?: { line: Fields; direct: boolean }, second?: { line: Fields; direct: boolean }): Fields | undefined {
  if (!first || !second) return (first ?? second)?.line;
  if (first.direct !== second.direct) return (first.direct ? first : second).line;
  if ((first.line.kind === 'none') !== (second.line.kind === 'none')) return (first.line.kind === 'none' ? second : first).line;
  return numeric(first.line.width) >= numeric(second.line.width) ? first.line : second.line;
}

// Shared by the PPTX SVG surface and Agent rasterizer. Paths are in an 8×8 tile.
export const pptxHatchPaths: Record<string, [string, number]> = {
  ltHorz: ['M 0 4 H 8', 1], dkHorz: ['M 0 4 H 8', 3], narHorz: ['M 0 2 H 8 M 0 6 H 8', 1],
  ltVert: ['M 4 0 V 8', 1], dkVert: ['M 4 0 V 8', 3], narVert: ['M 2 0 V 8 M 6 0 V 8', 1],
  ltDnDiag: ['M -4 0 L 4 8 M 4 0 L 12 8', 1], dkDnDiag: ['M -4 0 L 4 8 M 4 0 L 12 8', 3],
  wdDnDiag: ['M 0 0 L 8 8 M -8 0 L 0 8 M 8 0 L 16 8', 2],
  ltUpDiag: ['M -4 8 L 4 0 M 4 8 L 12 0', 1], dkUpDiag: ['M -4 8 L 4 0 M 4 8 L 12 0', 3],
  wdUpDiag: ['M 0 8 L 8 0 M -8 8 L 0 0 M 8 8 L 16 0', 2],
  horz: ['M 0 4 H 8', 1], vert: ['M 4 0 V 8', 1],
  cross: ['M 0 4 H 8 M 4 0 V 8', 1],
  diagCross: ['M -4 0 L 4 8 M 4 0 L 12 8 M -4 8 L 4 0 M 4 8 L 12 0', 1],
  upDiag: ['M -4 8 L 4 0 M 4 8 L 12 0', 1], dnDiag: ['M -4 0 L 4 8 M 4 0 L 12 8', 1],
};
export const pptxBayer = [0, 8, 2, 10, 12, 4, 14, 6, 3, 11, 1, 9, 15, 7, 13, 5];
