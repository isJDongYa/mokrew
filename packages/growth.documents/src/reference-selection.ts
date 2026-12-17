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
    case 'docx': excerpt = await wordSelection(project, anchor, materialize); break;
    case 'pptx': {
      const result = fields(await project({ view: 'selection-reference', anchor }));
      if (typeof result.text !== 'string') throw unavailable();
      excerpt = result.text;
      break;
    }
    case 'pdf': excerpt = await pdfSelection(project, anchor); break;
    case 'xlsx': excerpt = text(fields(await project({ view: 'selection-reference', sheet: anchor.sheet, ranges: anchor.ranges, materialize })).text); break;
  }
  if (materialize && excerpt.trim()) return excerpt.slice(0, 100_000);
}
