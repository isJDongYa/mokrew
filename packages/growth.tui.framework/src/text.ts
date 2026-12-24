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
import { itemAt } from '@mokrew/contracts/field-values';
import { Buffer } from './buffer.js';
import { type Rect } from './geometry.js';
import { DEFAULT_STYLE, mergeStyle, type Style } from './style.js';
import { measureTextWidth, segmentGraphemes } from './width.js';

export type TextAlign = 'left' | 'center' | 'right';

export interface Span {
  text: string;
  style: Style;
}

export interface Line {
  spans: Span[];
  plainText: string;
  width: number;
}

export interface StyledText {
  lines: Line[];
}

export type TextInput = string | Line | StyledText | Array<string | Line>;

export function span(text: string, nextStyle: Style = DEFAULT_STYLE): Span {
  return { text, style: { ...nextStyle } };
}

export function line(input: string | Span[], nextStyle: Style = DEFAULT_STYLE): Line {
  const spans = typeof input === 'string'
    ? [span(input, nextStyle)]
    : input.map((entry) => ({ text: entry.text, style: { ...entry.style } }));
  const plainText = spans.map((entry) => entry.text).join('');
  return {
    spans,
    plainText,
    width: measureTextWidth(plainText),
  };
}

export function styledText(input: Array<string | Line>): StyledText {
  return {
    lines: input.map((entry) => typeof entry === 'string' ? line(entry) : entry),
  };
}

export function normalizeText(input: TextInput, nextStyle: Style = DEFAULT_STYLE): StyledText {
  if (typeof input === 'string') {
    return styledText(input.split('\n').map((entry) => line(entry, nextStyle)));
  }
  if (Array.isArray(input)) {
    return styledText(input.map((entry) => typeof entry === 'string' ? line(entry, nextStyle) : entry));
  }
  if ('lines' in input) {
    return {
      lines: input.lines.map((entry) => cloneLine(entry)),
    };
  }
  return styledText([cloneLine(input)]);
}

export function wrapLine(input: Line, width: number): Line[] {
  const maxWidth = Math.max(1, Math.floor(width));
  const rows: Span[][] = [[]];
  let rowWidth = 0;

  for (const nextSpan of input.spans) {
    for (const grapheme of segmentGraphemes(nextSpan.text)) {
      const graphemeWidth = measureTextWidth(grapheme);
      if (rowWidth > 0 && rowWidth + graphemeWidth > maxWidth) {
        // Keep closing CJK punctuation with the preceding grapheme, even across styled spans.
        const previous = itemAt(rows, rows.length - 1);
        const last = itemAt(previous, previous.length - 1);
        if (previous.length > 1 && /^[，。！？、；：）】》」』”’]$/u.test(grapheme)
          && measureTextWidth(last.text) + graphemeWidth <= maxWidth) {
          previous.pop();
          rows.push([last]);
          rowWidth = measureTextWidth(last.text);
        } else {
          rows.push([]);
          rowWidth = 0;
        }
      }
      itemAt(rows, rows.length - 1).push(span(grapheme, nextSpan.style));
      rowWidth += graphemeWidth;
    }
  }

  return rows.map((spans) => mergeAdjacentSpans(spans)).map((spans) => line(spans));
}

export function renderLine(
  buffer: Buffer,
  area: Rect,
  input: Line,
  options: { align?: TextAlign; baseStyle?: Style } = {},
): void {
  if (area.width <= 0 || area.height <= 0) return;
  const clipped = clipLine(input, area.width);
  const startX = area.x + resolveAlignOffset(area.width, clipped.width, options.align ?? 'left');
  let cursorX = startX;
  const baseStyle = options.baseStyle ?? DEFAULT_STYLE;

  for (const nextSpan of clipped.spans) {
    const merged = mergeStyle(baseStyle, nextSpan.style);
    const result = buffer.writeText(cursorX, area.y, nextSpan.text, merged);
    cursorX = result.x;
  }
}

export function clipLine(input: Line, maxWidth: number): Line {
  let width = 0;
  const output: Span[] = [];
  for (const nextSpan of input.spans) {
    let text = '';
    for (const grapheme of segmentGraphemes(nextSpan.text)) {
      const nextWidth = measureTextWidth(grapheme);
      if (width + nextWidth > maxWidth) break;
      text += grapheme;
      width += nextWidth;
    }
    if (text) output.push(span(text, nextSpan.style));
    if (width >= maxWidth) break;
  }
  return line(output);
}

export function padLineText(text: string, width: number): string {
  return text + ' '.repeat(Math.max(0, width - measureTextWidth(text)));
}

function cloneLine(input: Line): Line {
  return line(input.spans);
}

function mergeAdjacentSpans(spans: Span[]): Span[] {
  const merged: Span[] = [];
  for (const nextSpan of spans) {
    const previous = merged.at(-1);
    if (previous && JSON.stringify(previous.style) === JSON.stringify(nextSpan.style)) {
      previous.text += nextSpan.text;
    } else {
      merged.push(span(nextSpan.text, nextSpan.style));
    }
  }
  return merged;
}

function resolveAlignOffset(width: number, contentWidth: number, align: TextAlign): number {
  if (align === 'right') return Math.max(0, width - contentWidth);
  if (align === 'center') return Math.max(0, Math.floor((width - contentWidth) / 2));
  return 0;
}
