import type { OfficeAnchor } from '@mokrew/contracts/references';

type Fields = Record<string, unknown>;
type Project = (request: Fields) => Promise<unknown>;
const fields = (value: unknown): Fields => value && typeof value === 'object' && !Array.isArray(value) ? value as Fields : {};
const list = (value: unknown): Fields[] => Array.isArray(value) ? value.map(fields) : [];
const text = (value: unknown): string => typeof value === 'string' ? value : '';
const unavailable = () => new Error('文档选区已失效，请重新选择');

async function wordSelection(project: Project, anchor: Extract<OfficeAnchor, { format: 'docx' }>, materialize: boolean) {
  const result = fields(await project({ view: 'word-reference-selection', anchor, materialize }));
  if (typeof result.text !== 'string') throw unavailable();
  return result.text;
}

function slideShapes(elements: Fields[]): Fields[] {
  return elements.flatMap(item => [item, ...slideShapes(list(item.children))]);
}

async function slideSelection(project: Project, anchor: Extract<OfficeAnchor, { format: 'pptx' }>): Promise<string> {
  const presentation = fields(fields(await project({ view: 'workbench' })).presentation);
  const slide = list(presentation.slides).find(item => item.id === anchor.slideId);
  if (!slide) throw unavailable();
  const shapes = slideShapes(list(slide.elements));
  const selected = anchor.shapes.map(id => shapes.find(shape => shape.id === id));
  if (selected.some(shape => !shape)) throw unavailable();
  if (anchor.range) {
    const source = text(selected.find(shape => shape?.id === anchor.range!.shapeId)?.text);
    if (anchor.range.end > source.length) throw unavailable();
    return source.slice(anchor.range.start, anchor.range.end);
  }
  if (anchor.cell) {
    const shape = selected[0];
    const rows = list(fields(shape?.table).rows);
    const cell = rows.flatMap((row, y) => list(row.cells).map((cell, x) =>
      ({ ...cell, id: cell.id || `${shape?.id}:cell:${y}:${x}` }))).find(item => item.id === anchor.cell);
    if (!cell) throw unavailable();
    return text(fields(cell).text) || list(fields(cell).paragraphs).map(paragraph =>
      text(paragraph.text) || list(paragraph.runs).map(run => text(run.text)).join('')).join('\n');
  }
  return selected.map(shape => text(shape?.text)).filter(Boolean).join('\n');
}

function pdfTargetIndex(items: Fields[], address: Fields): number {
  return items.findIndex(item => {
    const source = { ...item, ...fields(item.source), ...fields(item.astSelection), ...fields(item.editTarget) };
    if (address.nodeId) {
      return address.nodeId === source.nodeId && (!address.documentId || address.documentId === source.documentId)
        && (address.streamIndex === undefined || address.streamIndex === source.streamIndex)
        && (address.textOperandIndex === undefined || address.textOperandIndex === source.textOperandIndex);
    }
    const keys = ['occurrenceId', 'id', 'key', 'objectRef', 'ref', 'name', 'resourceId', 'streamObjectNumber',
      'streamGenerationNumber', 'operatorIndex', 'textOperandIndex', 'paintOrder', 'formName']
      .filter(key => address[key] !== undefined);
    return keys.length > 0 && keys.every(key => Array.isArray(address[key])
      ? JSON.stringify(address[key]) === JSON.stringify(source[key]) : address[key] === source[key]);
  });
}

async function pdfSelection(project: Project, anchor: Extract<OfficeAnchor, { format: 'pdf' }>): Promise<string> {
  const snapshot = fields(await project({ view: 'workbench', page: anchor.page }));
  const page = list(snapshot.pages).find(item => item.pageNumber === anchor.page);
  if (!page || anchor.rect && (anchor.rect.width < 0 || anchor.rect.height < 0)) throw unavailable();
  const runs = list(page.textItems);
  const objects: Record<string, Fields[]> = {
    page: [page], annotation: list(page.annotations), field: list(snapshot.formFields),
    image: list(page.images), path: list(page.pathHits), form: list(page.formHits),
  };
  for (const item of anchor.targets ?? []) {
    const candidates = objects[item.type];
    if (candidates && Object.keys(item.address).length && pdfTargetIndex(candidates, item.address) < 0) throw unavailable();
  }
  const start = anchor.targets?.find(item => item.type === 'text-anchor');
  const end = anchor.targets?.find(item => item.type === 'text-focus');
  if (start && end) {
    const first = pdfTargetIndex(runs, start.address), last = pdfTargetIndex(runs, end.address);
    const from = Number(start.address.offset), to = Number(end.address.offset);
    if (first < 0 || last < 0 || !Number.isSafeInteger(from) || !Number.isSafeInteger(to)
      || from < 0 || to < 0 || from > text(runs[first]?.text).length || to > text(runs[last]?.text).length) throw unavailable();
    if (first === last) return text(runs[first]?.text).slice(Math.min(from, to), Math.max(from, to));
    const [left, right, low, high] = first < last ? [first, last, from, to] : [last, first, to, from];
    return runs.slice(left, right + 1).map((item, index) =>
      text(item.text).slice(index === 0 ? low : 0, left + index === right ? high : undefined)).join('\n');
  }
  const targets = anchor.targets?.filter(item => item.type === 'text') ?? [];
  const selected = targets.map(item => {
    const index = pdfTargetIndex(runs, item.address);
    if (index < 0) throw unavailable();
    return text(runs[index]?.text);
  });
  if (!anchor.text) return selected.join('\n');
  if (!selected.length || anchor.text.end > selected[0]!.length) throw unavailable();
  return selected[0]!.slice(anchor.text.start, anchor.text.end);
}

export async function readOfficeSelection(project: Project, anchor: OfficeAnchor, materialize: boolean): Promise<string | undefined> {
  let excerpt: string;
  switch (anchor.format) {
    case 'docx': excerpt = await wordSelection(project, anchor, materialize); break;
    case 'pptx': excerpt = await slideSelection(project, anchor); break;
    case 'pdf': excerpt = await pdfSelection(project, anchor); break;
    case 'xlsx': excerpt = text(fields(await project({ view: 'selection-reference', sheet: anchor.sheet, ranges: anchor.ranges, materialize })).text); break;
  }
  if (materialize && excerpt.trim()) return excerpt.slice(0, 100_000);
}
