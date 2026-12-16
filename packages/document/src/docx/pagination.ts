/** Logical UTF-16 ranges in reading order. Repeated table headers retain their first occurrence. */
export type WordPagePosition = { label: string; section: number; sectionPages: number; physical?: number };
export type WordPageFragment = WordPagePosition & { start: number; end: number; physical: number };
export type WordPageMap = {
  count: number;
  paragraphs: Record<string, WordPagePosition>;
  fragments?: Record<string, readonly WordPageFragment[]>;
  fields?: Record<string, WordPagePosition>;
};

export function wordPageAt(layout: WordPageMap | undefined, id: string, offset: number,
  affinity: 'forward' | 'backward' = 'forward'): WordPagePosition | undefined {
  if (!layout || !Number.isSafeInteger(offset) || offset < 0) return undefined;
  const fragments = layout.fragments?.[id];
  if (!fragments?.length) return layout.paragraphs[id];
  let edge: WordPageFragment | undefined;
  for (const fragment of fragments) {
    if (offset < fragment.start || offset > fragment.end) continue;
    if (affinity === 'forward' ? offset < fragment.end : offset > fragment.start) return fragment;
    edge ??= fragment;
  }
  return edge;
}

export { defaultWordNoteFormat, pageNumberText, wordFootnoteCounter, wordFootnotesRestartByPage } from './note-numbering.js';
