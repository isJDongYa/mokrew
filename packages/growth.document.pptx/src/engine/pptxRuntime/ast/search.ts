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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { pptxSlideLabel } from './slideLabel.js';
import { textBoundaries } from './textBoundaries.js';
import { pptxLiteralPattern } from '../presentation/search.js';

type TextBody = { text?: string; paragraphs?: readonly { text?: string }[] };
type TextCell = { id: string; text?: string; textBody?: TextBody; horizontalMerge?: boolean; verticalMerge?: boolean };
type Shape = { id: string; name?: string; text?: string; textBody?: TextBody; hidden?: boolean;
  children?: readonly Shape[]; rows?: readonly { cells: readonly TextCell[] }[] };
type Slide = { id?: string; notes?: { readonly text?: string }; name?: string; elements: readonly Shape[]; inheritedElements?: readonly Shape[] };
type Segment = Readonly<{ shape: string; name: string; inherited: boolean; value: string; cell?: string; paragraph?: number }>;
type Match = Omit<Segment, 'value'> & { slideId?: string; nodeId?: string; page: number; slide: string; offset: number; length: number; excerpt: string };

// Only immutable live slides are keys. An edit replaces its affected slide, and the old segments
// can be collected when no undo snapshot references it. Page numbering still follows the current roster.
const derivedSlideText = new WeakMap<Slide, readonly Segment[]>();

function textSegments(slide: Slide): readonly Segment[] {
  const cached = derivedSlideText.get(slide);
  if (cached) return cached;
  const segments: Segment[] = [];
  function collect(shapes: readonly Shape[], inherited: boolean): void {
    for (const shape of shapes) {
      if (shape.hidden) continue;
      const context = { shape: shape.id, name: shape.name ?? '', inherited };
      const paragraphs = shape.textBody?.paragraphs;
      if (paragraphs?.length) {
        for (const [paragraph, item] of paragraphs.entries()) {
          if (item.text) segments.push({ ...context, paragraph, value: item.text });
        }
      } else if (shape.text) segments.push({ ...context, value: shape.text });
      for (const row of shape.rows ?? []) for (const cell of row.cells) {
        if (cell.horizontalMerge || cell.verticalMerge) continue;
        const value = cell.text ?? cell.textBody?.text;
        if (value) segments.push({ ...context, cell: cell.id, value });
      }
      if (shape.children?.length) collect(shape.children, inherited);
    }
  }
  collect(slide.inheritedElements ?? [], true);
  collect(slide.elements, false);
  derivedSlideText.set(slide, segments);
  return segments;
}

export function* pptxSearchMatches(presentation: { slides: readonly Slide[] }, query: string, page?: number,
  includeNotes = false): Generator<Match, void, void> {
  if (!query) return;
  const pattern = pptxLiteralPattern(query);
  const endPage = page ?? presentation.slides.length;
  for (let index = (page ?? 1)-1; index < endPage; index++) {
    const slide = presentation.slides[index];
    if (!slide) continue;
    const segments = textSegments(slide);
    const notes = includeNotes && slide.notes?.text;
    for (let i=0; i<segments.length+(notes ? 1 : 0); i++) {
      const source:Segment = segments[i] ?? { shape:'', name:'', inherited:false, value:String(notes) };
      const value = source.value;
      let bounds: ReturnType<typeof textBoundaries> | undefined;
      // Literal queries are non-empty. Reuse this call's global expression
      // instead of cloning it per paragraph, preserving Unicode case folding.
      pattern.lastIndex = 0;
      let hit: RegExpExecArray | null;
      while ((hit = pattern.exec(value)) !== null) {
        const offset = hit.index;
        const length = hit[0].length;
        bounds ??= textBoundaries(value);
        if (!bounds.valid(offset, offset + length)) continue;
        const start = bounds.ceil(Math.max(0, offset - 24));
        const end = bounds.floor(Math.min(value.length, offset + length + 38));
        const excerpt = (start ? '…' : '') + value.slice(start, end).replace(/\s+/gu, ' ') + (end < value.length ? '…' : '');
        const { value:_value, ...segment } = source;
        const nodeId = !slide.id || segment.inherited ? undefined : segment.shape
          ? 'pptx:shape:' + slide.id + ':' + segment.shape : 'pptx:slide:' + slide.id;
        yield omitUndefined({ ...segment, slideId: slide.id, nodeId, page: index + 1, slide: pptxSlideLabel(slide, index) ?? '', offset, length, excerpt });
      }
    }
  }
}
