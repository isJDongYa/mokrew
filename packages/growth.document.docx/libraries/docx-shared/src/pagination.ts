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
import { wordResultSwitch } from './table-formula.js';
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

// One running head may be shared by many pages. Resolve each occurrence
// against the paginated body instead of modifying the cached field result.
export function wordRunningHeading(instruction: string, physical: number,
  styles: readonly {id: string; name: string}[],
  headings: readonly {page: number; styleId: string; text: string}[]): string | undefined {
  const match = /^STYLEREF\s+(?:"([^"]+)"|([^\s\\]+))((?:\s+\\(?:l|\*\s+MERGEFORMAT))*)\s*$/iu.exec(instruction);
  if (!match) return;
  const name = (match[1] ?? match[2] ?? '').toLowerCase();
  const id = styles.find(style => style.name.toLowerCase() === name || style.id.toLowerCase() === name)?.id ?? name;
  const last = /\\l\b/iu.test(match[3] ?? '');
  let previous: string | undefined, local: string | undefined;
  for (const h of headings) {
    if (h.styleId.toLowerCase() !== id.toLowerCase()) continue;
    if (h.page < physical) previous = h.text;
    else if (h.page === physical) {
      local = h.text;
      if (!last) return local;
    } else return local ?? previous ?? h.text;
  }
  return local ?? previous;
}

// Page placeholders repeat across the printed sheets. Apply the field's
// general format to each live value, independently of the last cached run.
export function wordPageFieldText(instruction:string,value:string):string {
  if(!instruction.includes('\\*'))return value;
  const tokens=instruction.match(/"[^"]*"|\\\*|[^\s"\\]+|\\./gu)??[];
  for(let i=1;i<tokens.length;i++){
    if(tokens[i]!=='\\*')continue;
    const format=tokens[++i]?.replace(/^"|"$/gu,'');
    if(format)value=wordResultSwitch(value,format)??value;
  }
  return value;
}
