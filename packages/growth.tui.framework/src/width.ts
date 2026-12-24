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
function measureCodePoints(text: string): number {
  let width = 0;
  let previousWidth = 0;
  let previousCanBecomeEmoji = false;

  for (const char of Array.from(text)) {
    const codePoint = char.codePointAt(0);
    if (codePoint === undefined) continue;

    if (isVariationSelector(codePoint)) {
      if (codePoint === 0xfe0f && previousCanBecomeEmoji && previousWidth === 1) {
        width += 1;
        previousWidth = 2;
      }
      continue;
    }

    if (isCombiningMark(codePoint) || isControl(codePoint)) {
      continue;
    }

    const charWidth = isWideCodePoint(codePoint) ? 2 : 1;
    width += charWidth;
    previousWidth = charWidth;
    previousCanBecomeEmoji = isEmojiPresentationCandidate(codePoint);
  }

  return width;
}

export function measureGraphemeWidth(grapheme: string): number {
  if (grapheme.length === 1 && ascii.test(grapheme)) return 1;
  // Emoji sequences and flags occupy a single two-column glyph.
  if (/\p{Extended_Pictographic}.*[\u200d\u{1f3fb}-\u{1f3ff}]|^\p{Regional_Indicator}{2}$|\u20e3/u.test(grapheme)) return 2;
  return measureCodePoints(grapheme);
}

const segmenter = typeof Intl.Segmenter === 'function' ? new Intl.Segmenter(undefined, { granularity: 'grapheme' }) : undefined;
const ascii = /^[\x20-\x7e]*$/u;

export function measureTextWidth(text: string): number {
  if (ascii.test(text)) return text.length;
  return segmentGraphemes(text).reduce((sum, glyph) => sum + measureGraphemeWidth(glyph), 0);
}

export function segmentGraphemes(text: string): string[] {
  if (ascii.test(text)) return text.split('');
  if (segmenter) return Array.from(segmenter.segment(text), entry => entry.segment);

  const segments: string[] = [];
  for (const char of Array.from(text)) {
    const codePoint = char.codePointAt(0);
    if (
      codePoint !== undefined
      && segments.length > 0
      && (isCombiningMark(codePoint) || isVariationSelector(codePoint))
    ) {
      segments[segments.length - 1] += char;
    } else {
      segments.push(char);
    }
  }
  return segments;
}

function isControl(codePoint: number): boolean {
  return codePoint < 0x20 || (codePoint >= 0x7f && codePoint < 0xa0);
}

function isCombiningMark(codePoint: number): boolean {
  return (codePoint >= 0x0300 && codePoint <= 0x036f)
    || (codePoint >= 0x1ab0 && codePoint <= 0x1aff)
    || (codePoint >= 0x1dc0 && codePoint <= 0x1dff)
    || (codePoint >= 0x20d0 && codePoint <= 0x20ff)
    || (codePoint >= 0xfe20 && codePoint <= 0xfe2f);
}

function isVariationSelector(codePoint: number): boolean {
  return (codePoint >= 0xfe00 && codePoint <= 0xfe0f)
    || (codePoint >= 0xe0100 && codePoint <= 0xe01ef);
}

function isEmojiPresentationCandidate(codePoint: number): boolean {
  return codePoint === 0x00a9
    || codePoint === 0x00ae
    || codePoint === 0x203c
    || codePoint === 0x2049
    || codePoint === 0x2122
    || codePoint === 0x2139
    || (codePoint >= 0x2194 && codePoint <= 0x21aa)
    || (codePoint >= 0x231a && codePoint <= 0x27bf)
    || (codePoint >= 0x2934 && codePoint <= 0x2935)
    || (codePoint >= 0x2b05 && codePoint <= 0x2b55)
    || (codePoint >= 0x1f000 && codePoint <= 0x1faff);
}

function isWideCodePoint(codePoint: number): boolean {
  return (codePoint >= 0x1100 && codePoint <= 0x115f)
    || codePoint === 0x2329
    || codePoint === 0x232a
    || (codePoint >= 0x2e80 && codePoint <= 0xa4cf && codePoint !== 0x303f)
    || (codePoint >= 0xac00 && codePoint <= 0xd7a3)
    || (codePoint >= 0xf900 && codePoint <= 0xfaff)
    || (codePoint >= 0xfe10 && codePoint <= 0xfe19)
    || (codePoint >= 0xfe30 && codePoint <= 0xfe6f)
    || (codePoint >= 0xff00 && codePoint <= 0xff60)
    || (codePoint >= 0xffe0 && codePoint <= 0xffe6)
    || (codePoint >= 0x1f000 && codePoint <= 0x1faff)
    || (codePoint >= 0x20000 && codePoint <= 0x3fffd);
}

export function wrapText(text: string, width: number): string[] {
  const maximum = Math.max(1, width);
  return text.split('\n').flatMap(line => {
    const wrapped: string[] = [];
    let part = '';
    let columns = 0;
    for (const glyph of segmentGraphemes(line)) {
      const glyphWidth = measureGraphemeWidth(glyph);
      if (part && columns + glyphWidth > maximum) {
        wrapped.push(part);
        part = '';
        columns = 0;
      }
      part += glyph;
      columns += glyphWidth;
    }
    wrapped.push(part);
    return wrapped;
  });
}


export function textColumnWindow(text: string, start: number, width: number): string {
  if (start === 0 && ascii.test(text)) return text.slice(0, width);
  const end = start + width;
  let column = 0;
  let result = '';
  for (const glyph of segmentGraphemes(text)) {
    const span = measureGraphemeWidth(glyph);
    if (column >= end) break;
    if (column >= start && column + span <= end) result += glyph;
    else if (column < end && column + span > start) {
      result += ' '.repeat(Math.min(end, column + span) - Math.max(start, column));
    }
    column += span;
  }
  return result;
}
