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
import { resolvePdfSystemFont } from './pdfSystemFonts.js';

type OutlineOperation = 'm' | 'l' | 'c' | 'h';
type OutlineSegment = [OutlineOperation, ...number[]];
type FontPath =
  | { type: 'moveTo' | 'lineTo'; x: number; y: number }
  | { type: 'curveTo'; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { type: 'closePath' };
type Glyph = { width: number; path: OutlineSegment[] };
export function pdfSystemGlyphs(lines: string[], environment: Parameters<typeof resolvePdfSystemFont>[1], preferred='Helvetica') {
  const glyphs: Record<string, Glyph> = {};
  const characters = new Set(lines.flatMap(line => Array.from(line)));
  if (characters.size > 4096) throw new RangeError('Too many different characters in the editable PDF text');
  for (const char of characters) {
    if (/^\s$/u.test(char)) { glyphs[char] = { width: 278, path: [] }; continue }
    const codePoint = char.codePointAt(0);
    if (codePoint===undefined) continue;
    let selected: Glyph | undefined;
    for (const family of new Set([preferred,'SimSun','Helvetica'])) {
      resolvePdfSystemFont(family, environment, ({ trueTypeFont }) => {
        if (!trueTypeFont?.advanceWidth) return false;
        const id = trueTypeFont.glyphIndexForCodePoint(codePoint);
        if (!id) return false;
        const outline: FontPath[] | null = trueTypeFont.glyphPath(id);
        const width = trueTypeFont.advanceWidth(id);
        if (!outline?.length || width === null) return false;
        const scale = 1000 / trueTypeFont.unitsPerEm;
        const point = (number: number) => Math.round(number * scale * 1000) / 1000;
        const path = outline.map((step): OutlineSegment => {
          if (step.type === 'moveTo' || step.type === 'lineTo') return [step.type === 'moveTo' ? 'm' : 'l', point(step.x), point(step.y)];
          if (step.type === 'curveTo') return ['c', point(step.x1), point(step.y1), point(step.x2), point(step.y2), point(step.x3), point(step.y3)];
          return ['h'];
        });
        selected = { width: point(width), path };
        return true;
      });
      if (selected) break;
    }
    if (!selected) throw new Error('No local outline font can render PDF character ' + char + ' (U+' + codePoint?.toString(16).toUpperCase() + ')');
    glyphs[char] = selected;
  }
  return glyphs;
}
