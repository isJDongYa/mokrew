import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { paintDrawingBackground } from './slide-background.js';
import { shapePaint } from './slide-shape-geometry.js';

type Side = 'left' | 'right' | 'top' | 'bottom' | 'diagonalDown' | 'diagonalUp';
type PositionedCell = { row: number; col: number; lastRow: number; lastCol: number; style: Fields[] };
type ResourceUrl = (id: string) => Promise<string>;
const svgNamespace = 'http://www.w3.org/2000/svg';
const implicitGrid = Object.freeze({ kind: 'solid', color: '#CCD8E1', width: .75 });
const dashes: Record<string, number[]> = {
  dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

export function slideTableAppearance(base: Fields, slide: Fields, table: Fields, inheritedFill: Fields,
  pointSize: (point: number) => string, resource: ResourceUrl) {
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
  const x = (column: number) => rtl ? width - xs[column]! : xs[column]!;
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
      for (let r = row; r <= endRow; r++) for (let c = col; c <= endCol; c++) owners[r]![c] = origin;
    }
  }

  const paintCell = (cell: HTMLElement, row: number, col: number): Fields => {
    const origin = owners[row]?.[col];
    const layers = origin?.style ?? [];
    const fill = chooseFill(object(grid[row]?.[col]?.fill ?? layers.findLast(layer => layer.fill)?.fill));
    if (fill.kind && origin) {
      paintDrawingBackground(cell, fill, {
        width: Math.max(1, xs[origin.lastCol + 1]! - xs[col]!),
        height: Math.max(1, ys[origin.lastRow + 1]! - ys[row]!),
      }, resource);
    } else if (useFallback && !tableFill.kind && (firstRow && row === 0 || table.bandedRows && row % 2)) {
      cell.style.backgroundColor = '#eaf0f7';
    }
    return Object.assign({}, ...layers.map(layer => object(layer.text))) as Fields;
  };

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
  };

  const svg = document.createElementNS(svgNamespace, 'svg');
  svg.classList.add('slide-table-borders');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
  svg.setAttribute('preserveAspectRatio', 'none');
  const defs = document.createElementNS(svgNamespace, 'defs');
  const paints = new Map<Fields, string>();
  const segments: (() => void)[] = [];
  const stroke = (position: () => [number, number, number, number], line: Fields | undefined, segment: string) => {
    if (!line || line.kind === 'none') return;
    const thickness = line.width === undefined ? .75 : numeric(line.width);
    if (thickness <= 0) return;
    let color = paints.get(line);
    if (!color) {
      color = shapePaint(defs, chooseFill(line.fill ? object(line.fill) : line), width, height, numeric(table.rotation), resource);
      paints.set(line, color);
    }
    if (color === 'none') return;
    const path = document.createElementNS(svgNamespace, 'line');
    path.dataset.slideTableBorder = segment;
    const place = () => {
      const [x1, y1, x2, y2] = position();
      path.setAttribute('x1', String(x1));
      path.setAttribute('x2', String(x2));
      path.setAttribute('y1', String(y1));
      path.setAttribute('y2', String(y2));
    };
    place();
    segments.push(place);
    path.setAttribute('stroke', color);
    path.setAttribute('vector-effect', 'non-scaling-stroke');
    path.setAttribute('stroke-linecap', line.cap === 'rnd' ? 'round' : line.cap === 'sq' ? 'square' : 'butt');
    path.style.strokeWidth = pointSize(thickness);
    const custom = records(line.dashPattern);
    const dash = custom.length ? custom.flatMap(value => [numeric(value.dash) / 100, numeric(value.gap) / 100])
      : dashes[stringValue(line.dash)];
    if (dash) path.style.strokeDasharray = dash.map(value => pointSize(value * thickness)).join(' ');
    svg.append(path);
  };
  for (let r = 0; r <= rows.length; r++) {
    for (let c = 0; c < cols.length; c++) {
      if (r > 0 && r < rows.length && owners[r - 1]?.[c] === owners[r]?.[c]) continue;
      const outer = r === 0 || r === rows.length;
      const line = preferBorder(border(r - 1, c, 'bottom', outer), border(r, c, 'top', outer));
      stroke(() => [x(c), ys[r]!, x(c + 1), ys[r]!], line, `h:${r}:${c}`);
    }
  }
  for (let c = 0; c <= cols.length; c++) {
    for (let r = 0; r < rows.length; r++) {
      if (c > 0 && c < cols.length && owners[r]?.[c - 1] === owners[r]?.[c]) continue;
      const outer = c === 0 || c === cols.length;
      const line = preferBorder(border(r, c - 1, rtl ? 'left' : 'right', outer), border(r, c, rtl ? 'right' : 'left', outer));
      stroke(() => [x(c), ys[r]!, x(c), ys[r + 1]!], line, `v:${r}:${c}`);
    }
  }
  for (const { row, col, lastRow, lastCol } of positions) {
    const left = () => Math.min(x(col), x(lastCol + 1));
    const right = () => Math.max(x(col), x(lastCol + 1));
    stroke(() => [left(), ys[row]!, right(), ys[lastRow + 1]!], border(row, col, 'diagonalDown', false)?.line, `diag-down:${row}:${col}`);
    stroke(() => [left(), ys[lastRow + 1]!, right(), ys[row]!], border(row, col, 'diagonalUp', false)?.line, `diag-up:${row}:${col}`);
  }
  if (defs.childElementCount) svg.prepend(defs);
  return { rtl, paintCell, borders: svg,
    setTracks(widths: number[], heights: number[]) {
      xs = offsets(widths, width);
      ys = offsets(heights, height);
      for (const place of segments) place();
    },
    paintFrame: (node: HTMLElement) => paintDrawingBackground(node, tableFill, { width, height }, resource) };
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
