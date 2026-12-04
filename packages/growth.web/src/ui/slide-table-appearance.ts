import { numeric, object, records, solidColor, stringValue } from './office-ribbon.js';

type Fields = Record<string, unknown>;
type Side = 'left' | 'right' | 'top' | 'bottom' | 'diagonalDown' | 'diagonalUp';
type PositionedCell = { row: number; col: number; lastRow: number; lastCol: number; style: Fields[] };
const svgNamespace = 'http://www.w3.org/2000/svg';
const implicitGrid = Object.freeze({ kind: 'solid', color: '#CCD8E1', width: .75 });
const dashes: Record<string, number[]> = {
  dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

export function slideTableAppearance(base: Fields, slide: Fields, table: Fields, pointSize: (point: number) => string) {
  const options = object(base.tableStyles);
  const themes = object(options.themes);
  const theme = object(themes[stringValue(object(slide.theme).partPath)] ?? themes.default);
  const styleId = stringValue(table.styleId ?? options.defaultId).toUpperCase();
  const style = object(table.inlineTableStyle ?? theme[styleId]);
  const known = Object.keys(style).length > 0;
  const rows = records(table.rows);
  const cols = records(table.columns);
  const grid = rows.map(row => records(row.cells));
  const owners: (PositionedCell | undefined)[][] = grid.map(() => Array.from({ length: cols.length }));
  const positions: PositionedCell[] = [];
  const firstRow = table.firstRow === true;
  const lastRow = table.lastRow === true;
  const firstCol = table.firstColumn === true;
  const lastCol = table.lastColumn === true;

  for (const [row, cells] of grid.entries()) {
    for (const [col, cell] of cells.entries()) {
      if (cell.horizontalMerge || cell.verticalMerge) continue;
      const endRow = Math.min(rows.length - 1, row + Math.max(1, numeric(cell.rowSpan)) - 1);
      const endCol = Math.min(cols.length - 1, col + Math.max(1, numeric(cell.columnSpan)) - 1);
      const top = firstRow && row === 0;
      const bottom = lastRow && endRow === rows.length - 1;
      const left = firstCol && col === 0;
      const right = lastCol && endCol === cols.length - 1;
      const layers = ['wholeTbl'];
      if (table.bandedColumns && !left && !right) layers.push((col - Number(firstCol)) % 2 === 0 ? 'band1V' : 'band2V');
      if (table.bandedRows && !top && !bottom) layers.push((row - Number(firstRow)) % 2 === 0 ? 'band1H' : 'band2H');
      if (left) layers.push('firstCol');
      if (right) layers.push('lastCol');
      if (top) layers.push('firstRow');
      if (bottom) layers.push('lastRow');
      if ((top || bottom) && (left || right)) layers.push((top ? 'n' : 's') + (left ? 'w' : 'e') + 'Cell');
      const origin = { row, col, lastRow: endRow, lastCol: endCol, style: layers.map(name => object(style[name])) };
      positions.push(origin);
      for (let r = row; r <= endRow; r++) for (let c = col; c <= endCol; c++) owners[r]![c] = origin;
    }
  }

  const cellStyle = (row: number, col: number) => {
    const direct = grid[row]?.[col]?.fill;
    const layers = owners[row]?.[col]?.style ?? [];
    const preset = layers.findLast(layer => layer.fill)?.fill;
    const fallback = !known && (firstRow && row === 0 || table.bandedRows && row % 2) ? '#eaf0f7' : '';
    return { fill: direct || preset ? slidePaintCss(object(direct ?? preset)) : fallback,
      text: Object.assign({}, ...layers.map(layer => object(layer.text))) as Fields };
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
    if (!known && side !== 'diagonalDown' && side !== 'diagonalUp') return { line: implicitGrid, direct: false };
  };

  const svg = document.createElementNS(svgNamespace, 'svg');
  svg.classList.add('slide-table-borders');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('viewBox', '0 0 100 100');
  svg.setAttribute('preserveAspectRatio', 'none');
  const stroke = (x1: number, y1: number, x2: number, y2: number, line: Fields | undefined, segment: string) => {
    if (!line || line.kind === 'none') return;
    const color = transparentColor(line);
    const width = numeric(line.width);
    if (!color || width <= 0) return;
    const path = document.createElementNS(svgNamespace, 'line');
    path.dataset.slideTableBorder = segment;
    path.setAttribute('x1', String(x1));
    path.setAttribute('x2', String(x2));
    path.setAttribute('y1', String(y1));
    path.setAttribute('y2', String(y2));
    path.setAttribute('stroke', color);
    path.setAttribute('vector-effect', 'non-scaling-stroke');
    path.style.strokeWidth = pointSize(width);
    const dash = dashes[stringValue(line.dash)];
    if (dash) path.style.strokeDasharray = dash.map(value => pointSize(value * width)).join(' ');
    svg.append(path);
  };
  const xs = offsets(cols, 'width');
  const ys = offsets(rows, 'height');
  for (let r = 0; r <= rows.length; r++) {
    for (let c = 0; c < cols.length; c++) {
      if (r > 0 && r < rows.length && owners[r - 1]?.[c] === owners[r]?.[c]) continue;
      const outer = r === 0 || r === rows.length;
      const line = preferBorder(border(r - 1, c, 'bottom', outer), border(r, c, 'top', outer));
      stroke(xs[c]!, ys[r]!, xs[c + 1]!, ys[r]!, line, `h:${r}:${c}`);
    }
  }
  for (let c = 0; c <= cols.length; c++) {
    for (let r = 0; r < rows.length; r++) {
      if (c > 0 && c < cols.length && owners[r]?.[c - 1] === owners[r]?.[c]) continue;
      const outer = c === 0 || c === cols.length;
      const line = preferBorder(border(r, c - 1, 'right', outer), border(r, c, 'left', outer));
      stroke(xs[c]!, ys[r]!, xs[c]!, ys[r + 1]!, line, `v:${r}:${c}`);
    }
  }
  for (const { row, col, lastRow, lastCol } of positions) {
    stroke(xs[col]!, ys[row]!, xs[lastCol + 1]!, ys[lastRow + 1]!, border(row, col, 'diagonalDown', false)?.line, `diag-down:${row}:${col}`);
    stroke(xs[col]!, ys[lastRow + 1]!, xs[lastCol + 1]!, ys[row]!, border(row, col, 'diagonalUp', false)?.line, `diag-up:${row}:${col}`);
  }
  return { cellStyle, borders: svg };
}

function offsets(tracks: Fields[], field: 'height' | 'width'): number[] {
  const sizes = tracks.map(track => numeric(track[field]));
  const extent = sizes.reduce((sum, size) => sum + size, 0);
  if (!extent) return Array.from({ length: sizes.length + 1 }, (_, index) => index * 100 / (sizes.length || 1));
  let total = 0;
  return [0, ...sizes.map(size => (total += size) / extent * 100)];
}

function preferBorder(first?: { line: Fields; direct: boolean }, second?: { line: Fields; direct: boolean }): Fields | undefined {
  if (!first || !second) return (first ?? second)?.line;
  if (first.direct !== second.direct) return (first.direct ? first : second).line;
  if ((first.line.kind === 'none') !== (second.line.kind === 'none')) return (first.line.kind === 'none' ? second : first).line;
  return numeric(first.line.width) >= numeric(second.line.width) ? first.line : second.line;
}

function transparentColor(paint: Fields): string {
  const color = solidColor(paint);
  const opacity = Math.min(100, Math.max(0, 100 - numeric(paint.transparency)));
  return color && opacity < 100 ? `color-mix(in srgb, ${color} ${opacity}%, transparent)` : color;
}

export function slidePaintCss(fill: Fields): string {
  if (fill.kind === 'none') return 'transparent';
  if (fill.kind === 'gradient') {
    const stops = records(fill.stops).map(stop => {
      const color = transparentColor(stop);
      return color ? `${color} ${numeric(stop.position)}%` : '';
    }).filter(Boolean);
    return stops.length >= 2 ? `linear-gradient(${numeric(fill.angle) + 90}deg, ${stops.join(', ')})` : '';
  }
  if (fill.kind === 'pattern' && fill.preset === 'pct20') {
    const foreground = transparentColor(object(fill.foreground));
    const background = transparentColor(object(fill.background));
    return foreground && background ? `repeating-linear-gradient(135deg, ${foreground} 0 1px, ${background} 1px 5px)` : '';
  }
  return transparentColor(fill);
}
