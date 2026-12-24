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
import { assertPptxUnicode, textBoundaries } from './textBoundaries.js';
import { pptxLiteralPattern } from '../presentation/search.js';

type Run = { text: string; break?: boolean; fieldId?: string; fieldType?: string; math?: NonNullable<import('../presentation/drawingModel.js').PresentationRun['math']> };
type Paragraph = { text: string; runs: readonly Run[] };
type TextMatch = Readonly<{ paragraph: number; offset: number; length: number }>;

// Find the portion the edit actually changes. A search match can span
// styled runs and links even when only a few characters changed.
function changedSpan(from: string, to: string) {
  const oldText = textBoundaries(from), newText = textBoundaries(to);
  const limit = Math.min(from.length, to.length);
  let left = 0, right = 0;
  while (left < limit && from[left] === to[left]) left++;
  while (left) {
    const boundary = Math.min(oldText.floor(left), newText.floor(left));
    if (boundary === left) break;
    left = boundary;
  }
  while (left + right < limit && from[from.length - 1 - right] === to[to.length - 1 - right]) right++;
  while (right) {
    const boundary = Math.min(from.length - oldText.ceil(from.length - right), to.length - newText.ceil(to.length - right));
    if (boundary === right) break;
    right = boundary;
  }
  return { left, right, insert: to.slice(left, to.length - right) };
}

export function replacePptxParagraphText(paragraphs: readonly Paragraph[] | undefined, search: string,
  replacement: string, matchCase: boolean, limit: number, match?: TextMatch) {
  assertPptxUnicode(replacement);
  const pattern = pptxLiteralPattern(search, matchCase);
  let count = 0;
  let changed = false;
  const result = paragraphs?.map((paragraph, paragraphIndex) => {
    if (count >= limit || match && paragraphIndex !== match.paragraph) return paragraph;
    const runs = paragraph.runs;
    const updated = [...runs];
    let bounds: ReturnType<typeof textBoundaries> | undefined;
    const isProtected = (run: Run) => run.math || run.break || run.fieldId !== undefined || run.fieldType !== undefined;
    let paragraphOffset = 0;
    for (let start = 0; start < runs.length && count < limit;) {
      if (isProtected(itemAt(runs, start))) {
        paragraphOffset += itemAt(runs, start++).text?.length ?? 0;
        continue;
      }
      let end = start;
      let plain = '';
      const offsets: number[] = [];
      while (end < runs.length && !isProtected(itemAt(runs, end))) {
        offsets.push(plain.length);
        plain += itemAt(runs, end++).text ?? '';
      }
      const hits: { index: number; length: number }[] = [];
      for (const hit of plain.matchAll(pattern)) {
        if (match && (paragraphOffset + hit.index !== match.offset || hit[0].length !== match.length)) continue;
        bounds ??= textBoundaries(paragraph.text);
        const from = paragraphOffset + hit.index;
        if (!bounds.valid(from, from + hit[0].length)) continue;
        hits.push({ index: hit.index, length: hit[0].length });
        if (++count >= limit) break;
      }
      let last = offsets.length - 1;
      for (const { index, length } of hits.reverse()) {
        const matched = plain.slice(index, index + length);
        if (matched === replacement) continue;
        const { left, right, insert } = changedSpan(matched, replacement);
        const from = index + left, to = index + length - right;
        // Insertions use the run on the left, except at the very start of
        // the match, where the preceding run is outside the selection.
        const anchor = from === to && !left ? index : to - 1;
        while (last > 0 && itemAt(offsets, last) > anchor) last--;
        let first = last;
        while (first > 0 && itemAt(offsets, first) > from) first--;
        for (let runIndex = first; runIndex <= last; runIndex++) {
          const offset = itemAt(offsets, runIndex);
          const original = itemAt(updated, start + runIndex);
          const prefix = original.text.slice(0, Math.max(0, from - offset));
          const suffix = original.text.slice(to - offset);
          const text = prefix + (runIndex === first ? insert : '') + suffix;
          if (text !== original.text) updated[start + runIndex] = Object.freeze({ ...original, text });
        }
      }
      paragraphOffset += plain.length;
      start = end;
    }
    if (updated.every((run, index) => run === runs[index])) return paragraph;
    changed = true;
    return Object.freeze({ ...paragraph, runs: Object.freeze(updated), text: updated.map(run => run.text).join('') });
  });
  return { count, changed, paragraphs: changed ? Object.freeze(result) : paragraphs };
}
