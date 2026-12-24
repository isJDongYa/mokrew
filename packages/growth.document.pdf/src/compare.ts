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
import { itemAt, finite, isList, isObject } from '@mokrew/contracts/field-values';
import { isBox, isGlyphAdvance, isMatrix } from '@mokrew/contracts/pdf-values';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import { record } from '@mokrew/contracts/schema';

type Canvas = Awaited<ReturnType<CanvasEnvironment['context']>>;
type Rect = [left: number, top: number, right: number, bottom: number];
type Token = { text: string; box: Rect };
type Glyph = { start: number; end: number; box: Rect };
type Matrix = [number, number, number, number, number, number];
export type CapturedPdfPage = {
  name: string;
  total: number;
  page: number;
  width: number;
  height: number;
  image?: string;
  tokens: Token[];
};

function isToken(value: unknown): value is Token {
  return isObject(value) && typeof value.text==='string' && isBox(value.box);
}

export function capturedPage(value: unknown): CapturedPdfPage {
  if(!isObject(value) || typeof value.name!=='string' || !finite(value.total) || !finite(value.page)
    || !finite(value.width) || !finite(value.height) || (value.image!==undefined && typeof value.image!=='string')
    || !isList(value.tokens) || !value.tokens.every(isToken))throw new TypeError('Invalid PDF comparison page');
  const {name,total,page,width,height,image,tokens}=value;
  return {name,total,page,width,height,...(image !== undefined && { image }),tokens};
}

const segmenter = new Intl.Segmenter(undefined, { granularity: 'word' });

function glyphBounds(matrix: Matrix, start: number, end: number, size: number): Rect {
  const [a, b, c, d, x, y] = matrix;
  const points = [start, end].flatMap(offset => [-size * .23, size * .86].map((height): [number, number] => (
    [x + a * offset + c * height, y + b * offset + d * height]
  )));
  return [Math.min(...points.map(point => point[0])), Math.min(...points.map(point => point[1])),
    Math.max(...points.map(point => point[0])), Math.max(...points.map(point => point[1]))];
}

function union(a: Rect, b: Rect): Rect {
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
}

export function tokenizePdfComparison(runs: unknown[], width: number, height: number): Token[] {
  let text = '';
  const glyphs: Glyph[] = [];
  let previous: { endX: number; endY: number; angle: number; scale: number } | undefined;
  for (const raw of runs) {
    const run = record(raw);
    if (!isMatrix(run.transform)
      || typeof run.fontSize !== 'number' || !Number.isFinite(run.fontSize) || !isList(run.advances)) continue;
    const matrix = run.transform;
    const [a, b, , , x, y] = matrix;
    const direction = Math.atan2(b, a);
    const scale = Math.max(.001, Math.hypot(a, b));
    const size = run.fontSize;
    if (size === 0) continue;
    if (previous) {
      const vx = x - previous.endX, vy = y - previous.endY;
      const across = vx * Math.cos(direction) + vy * Math.sin(direction);
      const baseline = vy * Math.cos(direction) - vx * Math.sin(direction);
      const tolerance = Math.max(1, Math.abs(size) * Math.min(scale, previous.scale));
      if (Math.abs(direction - previous.angle) > .15 || Math.abs(baseline) > tolerance * .35 || across < -tolerance * .4) text += '\n';
      else if (across > tolerance * .17) text += ' ';
    }
    let offset = 0;
    for (const glyph of run.advances) {
      if (!isGlyphAdvance(glyph) || !finite(glyph[2])) continue;
      const advance = glyph[1];
      const glyphWidth = glyph[2] || size * .3;
      const start = text.length;
      text += glyph[0];
      const [left, low, right, high] = glyphBounds(matrix, offset, offset + glyphWidth, size);
      const box: Rect = [Math.max(0, left / width), Math.max(0, 1 - high / height),
        Math.min(1, right / width), Math.min(1, 1 - low / height)];
      if (box[2] > box[0] && box[3] > box[1]) glyphs.push({ start, end: text.length, box });
      offset += advance;
    }
    previous = { endX: x + a * offset, endY: y + b * offset, angle: direction, scale };
  }
  let glyphIndex = 0;
  const tokens: Token[] = [];
  for (const { segment, index } of segmenter.segment(text)) {
    if (!segment.trim()) continue;
    while (glyphs[glyphIndex] && itemAt(glyphs, glyphIndex).end <= index) glyphIndex++;
    let box: Rect | undefined;
    for (let position = glyphIndex; glyphs[position] && itemAt(glyphs, position).start < index + segment.length; position++) {
      const shape = itemAt(glyphs, position).box;
      box = box ? union(box, shape) : shape;
    }
    if (box) tokens.push({ text: segment.normalize('NFC'), box });
  }
  return tokens;
}

function sparseMatches(left: Token[], right: Token[], start: number, leftEnd: number, rightEnd: number): [number, number][] | undefined {
  const leftSize = leftEnd - start, rightSize = rightEnd - start;
  const limit = Math.min(768, leftSize + rightSize);
  if (Math.abs(leftSize - rightSize) > limit) return undefined;
  const center = limit + 1;
  const farthest = new Int32Array(2 * center + 1).fill(-1);
  farthest[center + 1] = 0;
  const history: Int32Array[] = [];
  const precedingDiagonal = (line: Int32Array, depth: number, diagonal: number) =>
    diagonal === -depth || diagonal !== depth && itemAt(line, center + diagonal - 1) < itemAt(line, center + diagonal + 1)
      ? diagonal + 1 : diagonal - 1;
  for (let depth = 0; depth <= limit; depth++) {
    history.push(farthest.slice());
    for (let diagonal = -depth; diagonal <= depth; diagonal += 2) {
      const previous = precedingDiagonal(farthest, depth, diagonal);
      let x = itemAt(farthest, center + previous) + (previous < diagonal ? 1 : 0);
      let y = x - diagonal;
      while (x < leftSize && y < rightSize && itemAt(left, start + x).text === itemAt(right, start + y).text) {
        x++;
        y++;
      }
      farthest[center + diagonal] = x;
      if (x < leftSize || y < rightSize) continue;
      const matches: [number, number][] = [];
      for (let step = depth; step >= 0; step--) {
        const line = itemAt(history, step);
        const back = precedingDiagonal(line, step, x - y);
        const fromX = itemAt(line, center + back);
        const fromY = fromX - back;
        while (x > fromX && y > fromY) {
          x--;
          y--;
          matches.push([start + x, start + y]);
        }
        x = fromX;
        y = fromY;
      }
      return matches.reverse();
    }
  }
  return undefined;
}

function matchedTokens(left: Token[], right: Token[]): [number, number][] {
  const matches: [number, number][] = [];
  let prefix = 0, suffix = 0;
  while (prefix < left.length && prefix < right.length && itemAt(left, prefix).text === itemAt(right, prefix).text) {
    matches.push([prefix, prefix]);
    prefix++;
  }
  while (suffix < left.length - prefix && suffix < right.length - prefix
    && itemAt(left, left.length - 1 - suffix).text === itemAt(right, right.length - 1 - suffix).text) suffix++;
  const leftEnd = left.length - suffix, rightEnd = right.length - suffix;
  const rows = leftEnd - prefix, cols = rightEnd - prefix;
  if (rows && cols && (rows + 1) * (cols + 1) <= 3_000_000) {
    const stride = cols + 1;
    const matrix = new Uint16Array((rows + 1) * stride);
    for (let i = rows - 1; i >= 0; i--) for (let j = cols - 1; j >= 0; j--) {
      const cell = i * stride + j;
      matrix[cell] = itemAt(left, i + prefix).text === itemAt(right, j + prefix).text
        ? 1 + itemAt(matrix, cell + stride + 1)
        : Math.max(itemAt(matrix, cell + stride), itemAt(matrix, cell + 1));
    }
    let i = 0, j = 0;
    while (i < rows && j < cols) {
      const cell = i * stride + j;
      if (itemAt(left, i + prefix).text === itemAt(right, j + prefix).text) {
        matches.push([i + prefix, j + prefix]);
        i++;
        j++;
      } else if (itemAt(matrix, cell + stride) >= itemAt(matrix, cell + 1)) i++;
      else j++;
    }
  } else if (rows && cols) {
    const aligned = sparseMatches(left, right, prefix, leftEnd, rightEnd);
    if (aligned) {
      for (const pair of aligned) matches.push(pair);
    } else {
      const uniquePositions = new Map<string, number>();
      for (let index = prefix; index < rightEnd; index++) {
        const token = itemAt(right, index).text;
        uniquePositions.set(token, uniquePositions.has(token) ? -1 : index);
      }
      let preceding = prefix - 1;
      for (let index = prefix; index < leftEnd; index++) {
        const position = uniquePositions.get(itemAt(left, index).text) ?? -1;
        if (position <= preceding) continue;
        matches.push([index, position]);
        preceding = position;
      }
    }
  }
  for (let index = 0; index < suffix; index++) matches.push([leftEnd + index, rightEnd + index]);
  return matches;
}

export function comparePdfText(left: Token[], right: Token[]) {
  const changes: { before: Token[]; after: Token[] }[] = [];
  let fromLeft = 0, fromRight = 0;
  for (const [toLeft, toRight] of [...matchedTokens(left, right), [left.length, right.length] as const]) {
    if (toLeft > fromLeft || toRight > fromRight) changes.push({ before: left.slice(fromLeft, toLeft), after: right.slice(fromRight, toRight) });
    fromLeft = toLeft + 1;
    fromRight = toRight + 1;
  }
  return changes;
}

export async function comparePdfPages(drawing: Canvas, left: CapturedPdfPage, right: CapturedPdfPage, signal: AbortSignal) {
  const pageWidth = Math.max(left.width, right.width, 1);
  const pageHeight = Math.max(left.height, right.height, 1);
  const scale = Math.min(1.5, 1200 / Math.max(pageWidth, pageHeight));
  const width = Math.max(1, Math.ceil(pageWidth * scale));
  const height = Math.max(1, Math.ceil(pageHeight * scale));
  const bufferPage = async (page: CapturedPdfPage) => {
    const canvas = drawing.createCanvas(width, height);
    const context = canvas.getContext('2d');
    context.fillStyle = '#ffffff';
    context.fillRect(0, 0, width, height);
    if (page.image) {
      const image = await drawing.loadImage(Buffer.from(page.image, 'base64'));
      context.drawImage(image, 0, 0, Math.max(1, Math.round(page.width * scale)), Math.max(1, Math.round(page.height * scale)));
    }
    return { canvas, context, pixels: context.getImageData(0, 0, width, height) };
  };
  const [base, revised] = await Promise.all([bufferPage(left), bufferPage(right)]);
  let changedPixels = 0;
  for (let index = 0; index < revised.pixels.data.length; index += 4) {
    if (index % (width * 4 * 64) === 0) signal.throwIfAborted();
    const change = Math.max(
      Math.abs(itemAt(base.pixels.data, index) - itemAt(revised.pixels.data, index)),
      Math.abs(itemAt(base.pixels.data, index + 1) - itemAt(revised.pixels.data, index + 1)),
      Math.abs(itemAt(base.pixels.data, index + 2) - itemAt(revised.pixels.data, index + 2)),
    );
    if (change > 20) {
      changedPixels++;
      revised.pixels.data[index] = 210;
      revised.pixels.data[index + 1] = 56;
      revised.pixels.data[index + 2] = 90;
    } else {
      for (let channel = 0; channel < 3; channel++) revised.pixels.data[index + channel] = 196 + itemAt(revised.pixels.data, index + channel) * .23;
    }
  }
  revised.context.putImageData(revised.pixels, 0, 0);
  const { tokens: before, ...original } = left;
  const { tokens: after, ...comparison } = right;
  return {
    original, comparison, difference: revised.canvas.toBuffer('image/png').toString('base64'),
    changedPixels, totalPixels: width * height, dimensionsChanged: left.width !== right.width || left.height !== right.height,
    hasText: before.length > 0 || after.length > 0, changes: comparePdfText(before, after),
  };
}
