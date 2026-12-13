import { Converter } from 'opencc-js';
import type { Fields } from './office-ribbon.js';

const simplified = Converter({ from: 'tw', to: 'cn' });
const traditional = Converter({ from: 'cn', to: 'tw' });

// Replace only the text in the intersecting runs. Keeping the original run indices
// and expected values lets the AST reject a stale selection without flattening styles.
export function slideChineseEdits(paragraphs: Fields[], range: { start: number; end: number } | undefined, toTraditional: boolean) {
  const replacements: Fields[] = [];
  const convert = toTraditional ? traditional : simplified;
  let offset = 0;
  paragraphs.forEach((p, paragraphIndex) => {
    const runs = Array.isArray(p.runs) ? p.runs as Fields[] : [];
    runs.forEach((run, runIndex) => {
      const expected = typeof run.text === 'string' ? run.text : '';
      const start = range ? Math.max(0, range.start - offset) : 0;
      const end = range ? Math.min(expected.length, range.end - offset) : expected.length;
      offset += expected.length;
      if (start >= end || run.math || run.field || run.fieldId || run.fieldType || run.break || run.hyperlink || run.action) return;
      const text = expected.slice(0, start) + convert(expected.slice(start, end)) + expected.slice(end);
      if (text !== expected) replacements.push({ paragraphIndex, runIndex, expected, text });
    });
    offset++;
  });
  return replacements;
}
