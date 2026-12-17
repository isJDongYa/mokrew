import type { OfficeAnchor } from '@mokrew/contracts/references';

type Fields = Record<string, unknown>;
type Project = (request: Fields) => Promise<unknown>;
const fields = (value: unknown): Fields => value && typeof value === 'object' && !Array.isArray(value) ? value as Fields : {};
const list = (value: unknown): Fields[] => Array.isArray(value) ? value.map(fields) : [];
const text = (value: unknown): string => typeof value === 'string' ? value : '';
const unavailable = () => new Error('文档选区已失效，请重新选择');

function *wordNodes(blocks: Fields[]): Generator<Fields> {
  for (const block of blocks) {
    yield block;
    for (const row of list(block.rows)) for (const cell of list(row.cells)) {
      yield cell;
      yield* wordNodes(list(cell.blocks));
    }
    for (const drawing of [...list(block.drawings), ...list(block.runs).flatMap(run => [fields(run.image), fields(run.drawing)])]) {
      const id = drawing.drawingId ?? drawing.id;
      if (id) yield { ...drawing, id };
    }
  }
}

async function wordSelection(project: Project, anchor: Extract<OfficeAnchor, { format: 'docx' }>): Promise<string> {
  const word = fields(fields(await project({ view: 'workbench', reviewMode: anchor.reviewMode })).word);
  const nodes = [...wordNodes(list(word.blocks))];
  if (anchor.start && anchor.end) {
    const paragraphs = nodes.filter(node => node.type === 'paragraph');
    const first = paragraphs.findIndex(node => node.id === anchor.start!.paragraphId);
    const last = paragraphs.findIndex(node => node.id === anchor.end!.paragraphId);
    if (first < 0 || last < first || anchor.start.offset > text(paragraphs[first]?.text).length
      || anchor.end.offset > text(paragraphs[last]?.text).length || first === last && anchor.end.offset < anchor.start.offset) throw unavailable();
    return paragraphs.slice(first, last + 1).map((node, index) =>
      text(node.text).slice(index === 0 ? anchor.start!.offset : 0, first + index === last ? anchor.end!.offset : undefined)).join('\n');
  }
  const ids = anchor.nodes ?? [];
  const table = nodes.find(node => node.id === anchor.tableId && node.type === 'table');
  const cells = list(table?.rows).flatMap(row => list(row.cells));
  const bounds = ids.map(id => cells.findIndex(cell => cell.id === id));
  const selected = bounds.length === 2 && bounds.every(index => index >= 0)
    ? cells.slice(Math.min(...bounds), Math.max(...bounds) + 1)
    : ids.map(id => nodes.find(node => node.id === id));
  if (selected.some(node => !node)) throw unavailable();
  return selected.flatMap(node => [text(node?.text), ...[...wordNodes(list(node?.blocks))].map(block => text(block.text))])
    .filter(Boolean).join('\n');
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

const pdfGraphemes = new Intl.Segmenter('und',{granularity:'grapheme'});

function pdfBoundary(item:Fields|undefined,offset:number) {
  const value=text(item?.text);
  if (!item || !Number.isSafeInteger(offset) || offset<0 || offset>value.length) throw unavailable();
  if (offset===0 || offset===value.length) return;
  if (pdfGraphemes.segment(value).containing(offset)?.index!==offset ||
      (Array.isArray(item.glyphs) && !list(item.glyphs).some(glyph=>glyph.start===offset)) ||
      (Array.isArray(item.compoundGlyphRanges) && item.compoundGlyphRanges.some(span=>
        Array.isArray(span) && span[0]<offset && span[1]>offset))) throw unavailable();
}

function pdfTargetIndex(items: Fields[], address: Fields): number {
  return items.findIndex(item => {
    const source = { ...item, ...fields(item.source), ...fields(item.astSelection), ...fields(item.editTarget) };
    if (address.revision !== undefined && address.revision !== source.revision) return false;
    if (address.occurrenceId !== undefined && address.occurrenceId !== source.occurrenceId) return false;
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
  const start = anchor.targets?.find(item => item.type === 'text-anchor');
  const end = anchor.targets?.find(item => item.type === 'text-focus');
  const anchorPage = Number(start?.address.pageNumber ?? anchor.page);
  const focusPage = Number(end?.address.pageNumber ?? anchor.page);
  if (!!start !== !!end || !Number.isSafeInteger(anchorPage) || !Number.isSafeInteger(focusPage)
    || Math.min(anchorPage, focusPage) < 1 || ![anchorPage,focusPage].includes(anchor.page)) throw unavailable();
  const read = async (pageNumber: number) => {
    const snapshot = fields(await project({ view:'pdf-agent-ast', selector:{scope:'selection', page:pageNumber} }));
    const page = list(snapshot.pages).find(item => item.pageNumber === pageNumber);
    if (!page) throw unavailable();
    return { page, snapshot, runs:list(page.textItems) };
  };
  const {page,snapshot,runs} = await read(anchor.page);
  if (anchor.rect && (anchor.rect.width < 0 || anchor.rect.height < 0)) throw unavailable();
  const objects: Record<string, Fields[]> = {
    page: [page], annotation: list(page.annotations), field: list(snapshot.formFields),
    image: list(page.images), path: list(page.pathHits), form: list(page.formHits),
  };
  for (const item of anchor.targets ?? []) {
    const candidates = objects[item.type];
    if (candidates && Object.keys(item.address).length && pdfTargetIndex(candidates, item.address) < 0) throw unavailable();
  }
  if (start && end) {
    const pages:string[] = [];
    for (let n = Math.min(anchorPage,focusPage); n <= Math.max(anchorPage,focusPage); n++) {
      const current = n === anchor.page ? {runs,snapshot} : await read(n);
      if (current.snapshot.documentId !== snapshot.documentId || current.snapshot.revision !== snapshot.revision) throw unavailable();
      const items = current.runs;
      const point = (address:Fields) => {
        const index = pdfTargetIndex(items,address);
        const offset = Number(address.offset);
        pdfBoundary(items[index],offset);
        return {index,offset};
      };
      const points = [n === anchorPage ? point(start.address) : undefined, n === focusPage ? point(end.address) : undefined];
      if (!items.length) continue;
      const [left,right] = [
        points[0] ?? (anchorPage < n ? {index:0,offset:0} : {index:items.length-1,offset:text(items.at(-1)?.text).length}),
        points[1] ?? (focusPage < n ? {index:0,offset:0} : {index:items.length-1,offset:text(items.at(-1)?.text).length}),
      ].sort((a,b)=>a.index-b.index || a.offset-b.offset);
      if (!left || !right) throw unavailable();
      let excerpt = '';
      for (let i = left.index; i <= right.index; i++) {
        const item = items[i]!;
        if (i !== left.index) excerpt += item.readingLine !== items[i-1]?.readingLine ? '\n' : item.spaceBefore ? ' ' : '';
        excerpt += text(item.text).slice(i === left.index ? left.offset : 0, i === right.index ? right.offset : undefined);
      }
      pages.push(excerpt);
    }
    return pages.join('\n');
  }
  const targets = anchor.targets?.filter(item => item.type === 'text') ?? [];
  const selected = targets.map(item => {
    const index = pdfTargetIndex(runs, item.address);
    if (index < 0) throw unavailable();
    return runs[index]!;
  });
  if (!anchor.text) return selected.map(run=>text(run.text)).join('\n');
  if (anchor.text.start>anchor.text.end) throw unavailable();
  pdfBoundary(selected[0],anchor.text.start);
  pdfBoundary(selected[0],anchor.text.end);
  return text(selected[0]!.text).slice(anchor.text.start, anchor.text.end);
}

export async function readOfficeSelection(project: Project, anchor: OfficeAnchor, materialize: boolean): Promise<string | undefined> {
  let excerpt: string;
  switch (anchor.format) {
    case 'docx': excerpt = await wordSelection(project, anchor); break;
    case 'pptx': excerpt = await slideSelection(project, anchor); break;
    case 'pdf': excerpt = await pdfSelection(project, anchor); break;
    case 'xlsx': excerpt = text(fields(await project({ view: 'selection-reference', sheet: anchor.sheet, ranges: anchor.ranges, materialize })).text); break;
  }
  if (materialize && excerpt.trim()) return excerpt.slice(0, 100_000);
}
