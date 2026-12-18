import { wordResultSwitch } from '@mokrew/document/docx/table-formula';
import { wordRunningHeading, wordPageAt, type WordPageFragment } from '@mokrew/document/docx/pagination';
import { wordFragmentStart, wordFragmentEnd } from './word-paragraph-flow.js';
import { records, stringValue, type Fields } from '../../office-ribbon.js';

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

function pageSections(pages: readonly HTMLElement[], sections: readonly Fields[]) {
  const counts = new Map<string, number>();
  for (const page of pages) {
    const ids = new Set([page.dataset.wordSection ?? '', ...Array.from(page.querySelectorAll<HTMLElement>('.word-section-flow[data-word-section]'),
      band => band.dataset.wordSection!)]);
    for (const id of ids) counts.set(id, (counts.get(id) ?? 0) + 1);
  }
  const sectionIndices = new Map(sections.map((section, index) => [stringValue(section.id), index + 1]));
  return { counts, sectionIndices };
}

export function wordFieldPagination(pages: readonly HTMLElement[], sections: readonly Fields[]) {
  return paragraphPositions(pages, pageSections(pages, sections));
}

function paragraphPositions(pages: readonly HTMLElement[], { counts, sectionIndices }: ReturnType<typeof pageSections>) {
  type Position = { label: string; section: number; sectionPages: number; physical: number };
  const paragraphs: Record<string, Position> = Object.create(null);
  const fields: Record<string, Position> = Object.create(null);
  const fragments: Record<string, WordPageFragment[]> = Object.create(null);
  const first = new Map<string, HTMLElement>();
  for (const [index, page] of pages.entries()) for (const element of page.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
    const id = element.dataset.paragraph!;
    const section = element.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection ?? '';
    const position = { label: page.dataset.pageLabel || String(index + 1), section: sectionIndices.get(section) ?? 1,
      sectionPages: counts.get(section) ?? 1, physical: index + 1 };
    // Track ranges only for repeated paragraphs. Measuring every single-page
    // paragraph would walk the entire document on every pagination pass.
    const head = first.get(id);
    if (head) {
      const spans = fragments[id] ??= [{ ...paragraphs[id]!, start: wordFragmentStart(head), end: wordFragmentEnd(head) }];
      spans.push({ ...position, start: wordFragmentStart(element), end: wordFragmentEnd(element) });
    } else {
      first.set(id, element);
      paragraphs[id] = position;
    }
    for (const marker of element.querySelectorAll<HTMLElement>('[data-word-field-id]')) fields[marker.dataset.wordFieldId!] ??= position;
  }
  return { count: pages.length, paragraphs, fields, fragments };
}

function paintRunningHeadings(pages: readonly HTMLElement[], word: Fields) {
  const selector = ':is(header,footer) [data-word-page-field="STYLEREF"]';
  if (!pages.some(page => page.querySelector(selector))) return;
  const styles = records(word.styles).map(s => ({id:stringValue(s.id), name:stringValue(s.name)}));
  const byId = new Map(records(word.blocks).filter(p => p.id && p.styleId).map(p => [p.id, p]));
  const headings = pages.flatMap((page, index) => Array.from(page.querySelectorAll<HTMLElement>('p[data-paragraph]'))
    .flatMap(p => {
      const paragraph = byId.get(p.dataset.paragraph);
      return paragraph ? [{page:index + 1, styleId:stringValue(paragraph.styleId), text:stringValue(paragraph.text)}] : [];
    }));
  for (const [i, page] of pages.entries()) for (const marker of page.querySelectorAll<HTMLElement>(selector)) {
    const heading = wordRunningHeading(marker.dataset.wordFieldInstruction ?? '', i + 1, styles, headings);
    if (heading !== undefined) marker.textContent = heading;
  }
}

export function paintWordReferencePageFields(pages: readonly HTMLElement[], word: Fields): void {
  paintRunningHeadings(pages, word);
  const markers = pages.flatMap(page => Array.from(page.querySelectorAll<HTMLElement>(
    '[data-word-page-field="PAGEREF"],[data-word-page-field="SECTION"],[data-word-page-field="SECTIONPAGES"]')));
  if (!markers.length) return;
  const sections = pageSections(pages, records(word.sections));
  let pagination: ReturnType<typeof paragraphPositions> | undefined;
  const anchors = new Map(records(word.bookmarks).filter(item=>item.shadowedBy===undefined).map(anchor => [stringValue(anchor.name).toLowerCase(), anchor]));
  for (const marker of markers) {
    const command = marker.dataset.wordPageField;
    if (command === 'PAGEREF') {
      const instruction = marker.dataset.wordFieldInstruction ?? '';
      if (/\\p(?:\s|$)/iu.test(instruction)) continue;
      const match = /^PAGEREF\s+(?:"([^"]+)"|([^\s\\]+))/iu.exec(instruction);
      const anchor = match && anchors.get((match[1] ?? match[2] ?? '').toLowerCase());
      if (!anchor) continue;
      pagination ??= paragraphPositions(pages, sections);
      const position = wordPageAt(pagination, stringValue(anchor.startParagraphId), Number(anchor.startOffset ?? 0));
      if (position) marker.textContent = wordPageFieldText(instruction,position.label);
    } else {
      // A shared header or footer has one AST field but a distinct rendering
      // per physical page. The nearest section also covers continuous breaks.
      const id = marker.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection;
      if (id === undefined) continue;
      const value = (command === 'SECTION' ? sections.sectionIndices : sections.counts).get(id);
      if (value !== undefined) marker.textContent = wordPageFieldText(marker.dataset.wordFieldInstruction??'',String(value));
    }
  }
}

type WordPagination = ReturnType<typeof wordFieldPagination>;
type Position = WordPagination['paragraphs'][string];

const paginationPassLimit = 4;

function samePosition(a: Position | undefined, b: Position | undefined) {
  return a?.label === b?.label && a?.physical === b?.physical && a?.section === b?.section && a?.sectionPages === b?.sectionPages;
}

function sameFragments(a: WordPagination, b: WordPagination, id: string) {
  const left = a.fragments?.[id] ?? [], right = b.fragments?.[id] ?? [];
  return left.length === right.length && left.every((f, index) => {
    const next = right[index]!;
    return f.start === next.start && f.end === next.end && samePosition(f, next);
  });
}

type Pass = {
  round: number; fromPages: number; toPages: number;
  paragraphCount: number; fieldCount: number; paragraphs: string[]; fields: string[];
};
export type WordPaginationReport = {
  status: 'stable' | 'cycle' | 'limit';
  passes: Pass[];
  cycleLength?: number;
};

export async function settleWordPagination(command: Fields, initial: WordPagination, unstableSourceRows: ReadonlySet<string>,
  stableFieldIds: readonly string[], render: (candidate: Fields) => Promise<WordPagination>,
  report?: (value: WordPaginationReport) => void): Promise<Fields | undefined> {
  const paragraphs = Object.keys(initial.paragraphs).filter(id => !unstableSourceRows.has(id));
  const moved = (a: WordPagination, b: WordPagination, id: string) =>
    !samePosition(a.paragraphs[id], b.paragraphs[id]) || !sameFragments(a, b, id);
  const matches = (a: WordPagination, b: WordPagination) => a.count === b.count &&
    paragraphs.every(id => !moved(a,b,id)) && stableFieldIds.every(id => samePosition(a.fields[id],b.fields[id]));
  // Projection data contains positions, never a DOM tree or document text.
  // Compare the complete relevant state before truncating diagnostic samples.
  const states = [initial];
  const passes: Pass[] = [];
  for (let pass = 0; pass < paginationPassLimit; pass++) {
    const input = states[pass]!;
    const candidate = { ...command, pagination: input };
    const next = await render(candidate);
    const changedParagraphs = paragraphs.filter(id => moved(input,next,id));
    const changedFields = stableFieldIds.filter(id => !samePosition(input.fields[id], next.fields[id]));
    passes.push({ round: pass+1, fromPages: input.count, toPages: next.count,
      paragraphCount: changedParagraphs.length, fieldCount: changedFields.length,
      paragraphs: changedParagraphs.slice(0,32), fields: changedFields.slice(0,32) });
    if (input.count === next.count && !changedParagraphs.length && !changedFields.length) {
      report?.({ status:'stable', passes });
      return candidate;
    }
    states.push(next);
  }
  // A two-cycle may still settle while fonts load. Only classify it after
  // exhausting the same four attempts used for all other unstable layouts.
  const last = states.length-1;
  for (let i=last-2; i>=0; --i) {
    if (matches(states[i]!,states[last]!)) {
      report?.({status:'cycle',cycleLength:last-i,passes});
      return undefined;
    }
  }
  report?.({status:'limit',passes});
  return undefined;
}
