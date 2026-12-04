type TextBody = { text?: string; paragraphs?: readonly { text: string }[] };
type TextCell = { id: string; text?: string; textBody?: TextBody; horizontalMerge?: boolean; verticalMerge?: boolean };
type Shape = { id: string; name?: string; type: string; text?: string; textBody?: TextBody; hidden?: boolean;
  children?: readonly Shape[]; rows?: readonly { cells: readonly TextCell[] }[] };
type Slide = { name?: string; elements: readonly Shape[]; inheritedElements?: readonly Shape[] };
export type SearchablePresentation = { slides: readonly Slide[] };
type Match = { page: number; slide: string; shape: string; name: string; inherited: boolean;
  cell?: string; paragraph?: number; offset: number; length: number; excerpt: string };

export function searchPptxPresentation(presentation: SearchablePresentation, query: string, page?: number): Match[] {
  if (!query) return [];
  const matches: Match[] = [];
  const pattern = pptxLiteralPattern(query);
  for (const [index, slide] of presentation.slides.entries()) {
    if (page !== undefined && page !== index + 1) continue;
    function collect(shapes: readonly Shape[], inherited: boolean): void {
      for (const shape of shapes) {
        if (shape.hidden) continue;
        const context = { page: index + 1, slide: slide.name ?? '', shape: shape.id, name: shape.name ?? '', inherited };
        function scan(value: string, detail: Pick<Match, 'cell' | 'paragraph'> = {}): void {
          for (const hit of value.matchAll(pattern)) {
            const offset = hit.index;
            const length = hit[0].length;
            const start = Math.max(0, offset - 24);
            const end = Math.min(value.length, offset + length + 38);
            const excerpt = (start ? '…' : '') + value.slice(start, end).replace(/\s+/gu, ' ') + (end < value.length ? '…' : '');
            matches.push({ ...context, ...detail, offset, length, excerpt });
          }
        }
        const paragraphs = shape.textBody?.paragraphs;
        if (paragraphs?.length) for (const [paragraph, item] of paragraphs.entries()) scan(item.text, { paragraph });
        else scan(shape.text ?? '');
        for (const row of shape.rows ?? []) for (const cell of row.cells) {
          if (!cell.horizontalMerge && !cell.verticalMerge) scan(cell.text ?? cell.textBody?.text ?? '', { cell: cell.id });
        }
        if (shape.children?.length) collect(shape.children, inherited);
      }
    }
    collect(slide.inheritedElements ?? [], true);
    collect(slide.elements, false);
  }
  return matches;
}

export function pptxLiteralPattern(value: string, matchCase = false): RegExp {
  return new RegExp(value.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&'), matchCase ? 'gu' : 'giu');
}
