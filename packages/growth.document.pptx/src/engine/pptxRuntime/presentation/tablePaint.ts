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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import type { PresentationEdit } from '../presentationTypes.js';
import { normalizeSlideBackground } from './slideBackground.js';

export const PPTX_TABLE_CELL_LINES = Object.freeze({
  left: 'lnL', right: 'lnR', top: 'lnT', bottom: 'lnB', diagonalDown: 'lnTlToBr', diagonalUp: 'lnBlToTr',
});
export const PPTX_TABLE_FILLS = Object.freeze(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);
export const PPTX_TABLE_SCHEME_COLORS = Object.freeze([
  'bg1', 'tx1', 'bg2', 'tx2', 'dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink',
]);
type TableMatrix = readonly (readonly Pick<import('../presentationTypes.js').PresentationCell,
  'rowSpan' | 'columnSpan' | 'horizontalMerge' | 'verticalMerge'>[])[];
type BorderRange = { firstRow: number; lastRow: number; firstColumn: number; lastColumn: number };
type TableFill = ReturnType<typeof normalizeFill> | import('../ast/pictureFills.js').PictureFillProjection;
type TableBorder = ReturnType<typeof normalizeLine>;
export type TablePaint = {
  fill?: TableFill;
  border?: {target:string; line:TableBorder; range?: BorderRange};
};
export type TableCellPatch = { row:number; column:number; fill?:TableFill; borders:Record<string,TableBorder> };
export type TableSlot = { row:number; column:number; sides:string[] };
const EDGE_TARGETS = ['outside', 'left', 'right', 'top', 'bottom'];
const DIAGONALS = ['diagonalDown', 'diagonalUp'];
const RANGE_TARGETS = [...EDGE_TARGETS, ...DIAGONALS, 'all', 'none', 'inside', 'insideH', 'insideV'];
const DASH_STYLES = ['solid', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot'];

export function normalizePptxTablePaint(command: PresentationEdit, colors: Readonly<Record<string, string | undefined>> = {}, image?: import('../ast/pictureFills.js').PictureFillProjection) {
  const paint: TablePaint = {};
  if (command.fill !== undefined) paint.fill = image ?? normalizeFill(command.fill, colors);
  if (command.border !== undefined) {
    const { target, line, range } = requiredObject(command.border, 'table border');
    if (typeof target !== 'string') throw new TypeError('Invalid PPTX table border target');
    let region: Readonly<{ firstRow: number; lastRow: number; firstColumn: number; lastColumn: number }> | undefined;
    if (range !== undefined) {
      const {firstRow,lastRow,firstColumn,lastColumn} = requiredObject(range, 'table border range');
      if (typeof firstRow !== 'number' || typeof lastRow !== 'number' || typeof firstColumn !== 'number' || typeof lastColumn !== 'number')
        throw new RangeError('Invalid PPTX table border bounds');
      region = Object.freeze({firstRow,lastRow,firstColumn,lastColumn});
      if (command.fill !== undefined || command.borderSegment || !RANGE_TARGETS.includes(target)) {
        throw new TypeError('Invalid PPTX table border range operation');
      }
    } else if (!EDGE_TARGETS.includes(target) && !DIAGONALS.includes(target)) {
      throw new TypeError('Unsupported PPTX table border target');
    }
    paint.border = Object.freeze({ target, line: normalizeLine(target === 'none' ? { kind: 'none' } : line),
      ...(region ? {range:region} : {}) });
  }
  if (!Object.keys(paint).length) throw new TypeError('PPTX table paint requires a fill or border');
  return Object.freeze(paint);
}

export function pptxTablePaintRegion(matrix: TableMatrix, row: number, column: number, borderTarget?: string, segment = false, rtl = false, range?: BorderRange): TableSlot[] {
  if (range && borderTarget) return borderRangeSlots(matrix, row, column, borderTarget, range, rtl);
  const origin = matrix[row]?.[column];
  if (segment) {
    if (!origin || !borderTarget || !EDGE_TARGETS.slice(1).includes(borderTarget)) throw new Error('PPTX table border segment requires one cell side');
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
  const cells: { row: number; column: number; sides: string[] }[] = [];
  for (let dr = 0; dr < height; dr++) {
    for (let dc = 0; dc < width; dc++) {
      const cell = matrix[row + dr]?.[column + dc];
      if (!cell || Boolean(cell.horizontalMerge) !== (dc > 0) || Boolean(cell.verticalMerge) !== (dr > 0)) {
        throw new Error('PPTX table paint cannot apply to an inconsistent merge');
      }
      const sides: string[] = [];
      if (dc === 0 && dr === 0 && borderTarget && DIAGONALS.includes(borderTarget)) sides.push(borderTarget);
      if (dc === 0) sides.push(rtl ? 'right' : 'left');
      if (dc === width - 1) sides.push(rtl ? 'left' : 'right');
      if (dr === 0) sides.push('top');
      if (dr === height - 1) sides.push('bottom');
      cells.push({ row: row + dr, column: column + dc,
        sides: sides.filter(side => side === borderTarget || borderTarget === 'outside') });
    }
  }
  return cells;
}

// Grid edges belong to both adjoining physical slots, even when only one of
// those slots is in the selection. A diagonal instead belongs to a single owner.
function borderRangeSlots(matrix: TableMatrix, row: number, column: number, target: string, range: BorderRange, rtl: boolean) {
  const { firstRow: top, lastRow: bottom, firstColumn: first, lastColumn: last } = range;
  if (![top, bottom, first, last].every(Number.isInteger) || top < 0 || bottom >= matrix.length
      || first < 0 || last >= itemAt(matrix, 0).length || row < top || row > bottom || column < first || column > last
      || !matrix[row]?.[column] || matrix[row]?.[column]?.horizontalMerge || matrix[row]?.[column]?.verticalMerge) {
    throw new RangeError('Invalid PPTX table border bounds');
  }
  const slots = new Map<number,TableSlot>();
  const mark = (r: number, c: number, side: string) => {
    if (!matrix[r]?.[c]) return;
    const key = r * itemAt(matrix, 0).length + c;
    const slot = slots.get(key);
    if (slot) slot.sides.push(side);
    else slots.set(key, {row:r, column:c, sides:[side]});
  };
  const all = target === 'none' || target === 'all';
  const applies = (outer: boolean, side: string) => all || target === side || target === (outer ? 'outside' : 'inside');
  const checkMerge = (outer: boolean, merged: unknown) => {
    if (outer && merged) throw new Error('PPTX table border range cuts through a merged cell');
    return !merged;
  };
  for (let r = top; r <= bottom + 1; ++r) {
    for (let c = first; c <= last + 1; ++c) {
      const cell = matrix[r]?.[c];
      const outerH = r === top || r > bottom;
      const outerV = c === first || c > last;
      if (c <= last && checkMerge(outerH, cell?.verticalMerge)
        && applies(outerH, r === top ? 'top' : outerH ? 'bottom' : 'insideH')) {
        mark(r - 1, c, 'bottom');
        mark(r, c, 'top');
      }
      if (r <= bottom && checkMerge(outerV, cell?.horizontalMerge)
        && applies(outerV, outerV ? (c === first) !== rtl ? 'left' : 'right' : 'insideV')) {
        mark(r, c - 1, rtl ? 'left' : 'right');
        mark(r, c, rtl ? 'right' : 'left');
      }
      if (r <= bottom && c <= last && cell && !cell.verticalMerge && !cell.horizontalMerge) {
        for (const side of DIAGONALS) if (target === 'none' || target === side) mark(r, c, side);
      }
    }
  }
  return [...slots.values()];
}

function normalizeFill(value: unknown, colors: Readonly<Record<string, string | undefined>>) {
  if (value === null) return null;
  const { kind = 'solid', scheme, color, transparency } = requiredObject(value, 'table fill');
  if (kind === 'none') return Object.freeze({ kind: 'none' as const });
  if (kind === 'gradient' || kind === 'pattern') return normalizeSlideBackground(value);
  if (kind !== 'solid') throw new TypeError('Unsupported PPTX table fill');
  if (transparency !== undefined && (typeof transparency !== 'number' || !Number.isFinite(transparency) || transparency < 0 || transparency > 100)) {
    throw new RangeError('PPTX table fill transparency must be between 0 and 100');
  }
  const alpha = transparency === undefined ? {} : { transparency: Math.round(transparency * 1000) / 1000 };
  if (scheme !== undefined) {
    if (color !== undefined || typeof scheme !== 'string' || !PPTX_TABLE_SCHEME_COLORS.includes(scheme)) throw new TypeError('Invalid PPTX table theme color');
    return Object.freeze({ kind:'solid' as const, scheme, ...(colors[scheme] ? { color: colors[scheme] } : {}), ...alpha });
  }
  return Object.freeze({ kind:'solid' as const, color: normalizedColor(color), ...alpha });
}

function normalizeLine(value: unknown) {
  if (value === null) return null;
  const { kind = 'solid', width, color, dash = 'solid' } = requiredObject(value, 'table border line');
  if (kind === 'none') return Object.freeze({ kind:'none' as const, width: 0 });
  if (kind !== 'solid' || typeof dash !== 'string' || !DASH_STYLES.includes(dash)) throw new TypeError('Unsupported PPTX table border line');
  if (typeof width !== 'number' || !Number.isFinite(width) || width <= 0 || width > 1584 || Math.round(width * 12700) === 0) {
    throw new RangeError('PPTX table border width must fit the DrawingML line width');
  }
  return Object.freeze({ kind:'solid' as const, width: Math.round(width * 12700) / 12700, color: normalizedColor(color), dash });
}

function normalizedColor(color: unknown) {
  if (typeof color !== 'string' || !/^#?[0-9a-f]{6}$/iu.test(color)) throw new TypeError('PPTX table color must use six hexadecimal digits');
  return '#' + color.replace(/^#/u, '').toUpperCase();
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !isList(value);
}

function requiredObject(value: unknown, name: string) {
  if (!isRecord(value)) throw new TypeError(`PPTX ${name} must be an object`);
  return value;
}
