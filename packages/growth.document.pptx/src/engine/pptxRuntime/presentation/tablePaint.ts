// @ts-nocheck
export const PPTX_TABLE_CELL_LINES = Object.freeze({
  left: 'lnL', right: 'lnR', top: 'lnT', bottom: 'lnB', diagonalDown: 'lnTlToBr', diagonalUp: 'lnBlToTr',
});
export const PPTX_TABLE_FILLS = Object.freeze(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);
export const PPTX_TABLE_SCHEME_COLORS = Object.freeze([
  'bg1', 'tx1', 'bg2', 'tx2', 'dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink',
]);
const EDGE_TARGETS = ['outside', 'left', 'right', 'top', 'bottom'];
const DASH_STYLES = ['solid', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot'];

export function normalizePptxTablePaint(command, colors = {}) {
  const paint = {};
  if (command.fill !== undefined) paint.fill = normalizeFill(command.fill, colors);
  if (command.border !== undefined) {
    const { target, line } = requiredObject(command.border, 'table border');
    if (!EDGE_TARGETS.includes(target)) throw new TypeError('Unsupported PPTX table border target');
    paint.border = Object.freeze({ target, line: normalizeLine(line) });
  }
  if (!Object.keys(paint).length) throw new TypeError('PPTX table paint requires a fill or border');
  return Object.freeze(paint);
}

export function pptxTablePaintRegion(matrix, row, column, borderTarget, segment = false, rtl = false) {
  const origin = matrix[row]?.[column];
  if (segment) {
    if (!origin || !EDGE_TARGETS.slice(1).includes(borderTarget)) throw new Error('PPTX table border segment requires one cell side');
    const before = borderTarget === (rtl ? 'right' : 'left');
    const after = borderTarget === (rtl ? 'left' : 'right');
    const covered = before ? origin.horizontalMerge : after ? matrix[row]?.[column + 1]?.horizontalMerge
      : borderTarget === 'top' ? origin.verticalMerge : matrix[row + 1]?.[column]?.verticalMerge;
    if (covered) throw new Error('PPTX table border segment crosses a merged cell');
    return [{ row, column, sides: [borderTarget] }];
  }
  if (!origin || origin.horizontalMerge || origin.verticalMerge) throw new Error('PPTX table paint needs a visible cell');
  const height = Math.max(1, origin.rowSpan ?? 1);
  const width = Math.max(1, origin.columnSpan ?? 1);
  if (row + height > matrix.length) throw new Error('PPTX table merge extends beyond available rows');
  const cells = [];
  for (let dr = 0; dr < height; dr++) {
    for (let dc = 0; dc < width; dc++) {
      const cell = matrix[row + dr]?.[column + dc];
      if (!cell || Boolean(cell.horizontalMerge) !== (dc > 0) || Boolean(cell.verticalMerge) !== (dr > 0)) {
        throw new Error('PPTX table paint cannot apply to an inconsistent merge');
      }
      const sides = [];
      if (dc === 0) sides.push('left');
      if (dc === width - 1) sides.push('right');
      if (dr === 0) sides.push('top');
      if (dr === height - 1) sides.push('bottom');
      cells.push({ row: row + dr, column: column + dc,
        sides: sides.filter(side => side === borderTarget || borderTarget === 'outside') });
    }
  }
  return cells;
}

function normalizeFill(value, colors) {
  if (value === null) return null;
  const { kind = 'solid', scheme, color, transparency } = requiredObject(value, 'table fill');
  if (kind === 'none') return Object.freeze({ kind });
  if (kind !== 'solid') throw new TypeError('Unsupported PPTX table fill');
  if (transparency !== undefined && (!Number.isFinite(transparency) || transparency < 0 || transparency > 100)) {
    throw new RangeError('PPTX table fill transparency must be between 0 and 100');
  }
  const alpha = transparency === undefined ? {} : { transparency: Math.round(transparency * 1000) / 1000 };
  if (scheme !== undefined) {
    if (color !== undefined || !PPTX_TABLE_SCHEME_COLORS.includes(scheme)) throw new TypeError('Invalid PPTX table theme color');
    return Object.freeze({ kind, scheme, ...(colors[scheme] ? { color: colors[scheme] } : {}), ...alpha });
  }
  return Object.freeze({ kind, color: normalizedColor(color), ...alpha });
}

function normalizeLine(value) {
  if (value === null) return null;
  const { kind = 'solid', width, color, dash = 'solid' } = requiredObject(value, 'table border line');
  if (kind === 'none') return Object.freeze({ kind, width: 0 });
  if (kind !== 'solid' || !DASH_STYLES.includes(dash)) throw new TypeError('Unsupported PPTX table border line');
  if (!Number.isFinite(width) || width <= 0 || width > 1584 || Math.round(width * 12700) === 0) {
    throw new RangeError('PPTX table border width must fit the DrawingML line width');
  }
  return Object.freeze({ kind, width: Math.round(width * 12700) / 12700, color: normalizedColor(color), dash });
}

function normalizedColor(color) {
  if (typeof color !== 'string' || !/^#?[0-9a-f]{6}$/iu.test(color)) throw new TypeError('PPTX table color must use six hexadecimal digits');
  return '#' + color.replace(/^#/u, '').toUpperCase();
}

function requiredObject(value, name) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError(`PPTX ${name} must be an object`);
  return value;
}
