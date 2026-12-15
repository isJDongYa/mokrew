import { assertPptxUnicode, textBoundaries } from './textBoundaries.js';
import { pptxLiteralPattern } from '../presentation/search.js';

type Run = { text: string; break?: boolean; fieldId?: string; fieldType?: string; math?: unknown };
type Paragraph = { text: string; runs: readonly Run[] };
type TextMatch = Readonly<{ paragraph: number; offset: number; length: number }>;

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
      if (isProtected(runs[start]!)) {
        paragraphOffset += runs[start++]!.text?.length ?? 0;
        continue;
      }
      let end = start;
      let plain = '';
      const offsets: number[] = [];
      while (end < runs.length && !isProtected(runs[end]!)) {
        offsets.push(plain.length);
        plain += runs[end++]!.text ?? '';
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
        while (last > 0 && offsets[last]! >= index + length) last--;
        let first = last;
        while (first > 0 && offsets[first]! > index) first--;
        for (let runIndex = first; runIndex <= last; runIndex++) {
          const offset = offsets[runIndex]!;
          const original = updated[start + runIndex]!;
          const prefix = original.text.slice(0, Math.max(0, index - offset));
          const suffix = original.text.slice(index + length - offset);
          const text = prefix + (runIndex === first ? replacement : '') + suffix;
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
  return { count, changed, paragraphs: changed ? Object.freeze(result!) : paragraphs };
}
