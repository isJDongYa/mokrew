import { records, stringValue, type Fields } from '../../office-ribbon.js';

export function wordFieldPagination(pages: readonly HTMLElement[], sections: readonly Fields[]) {
  const counts = new Map<string, number>();
  for (const page of pages) {
    const ids = new Set([page.dataset.wordSection ?? '', ...Array.from(page.querySelectorAll<HTMLElement>('.word-section-flow[data-word-section]'),
      band => band.dataset.wordSection!)]);
    for (const id of ids) counts.set(id, (counts.get(id) ?? 0) + 1);
  }
  const sectionIndices = new Map(sections.map((section, index) => [stringValue(section.id), index + 1]));
  type Position = { label: string; section: number; sectionPages: number; physical: number };
  const paragraphs: Record<string, Position> = Object.create(null);
  const fields: Record<string, Position> = Object.create(null);
  for (const [index, page] of pages.entries()) for (const element of page.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
    const id = element.dataset.paragraph!;
    const section = element.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection ?? '';
    const position = { label: page.dataset.pageLabel || String(index + 1), section: sectionIndices.get(section) ?? 1,
      sectionPages: counts.get(section) ?? 1, physical: index + 1 };
    paragraphs[id] ??= position;
    for (const marker of element.querySelectorAll<HTMLElement>('[data-word-field-id]')) fields[marker.dataset.wordFieldId!] ??= position;
  }
  return { count: pages.length, paragraphs, fields };
}

export function paintWordReferencePageFields(pages: readonly HTMLElement[], word: Fields): void {
  const markers = pages.flatMap(page => Array.from(page.querySelectorAll<HTMLElement>(
    '[data-word-page-field="PAGEREF"],[data-word-page-field="SECTION"],[data-word-page-field="SECTIONPAGES"]')));
  if (!markers.length) return;
  const pagination = wordFieldPagination(pages, records(word.sections));
  const anchors = new Map(records(word.bookmarks).map(anchor => [stringValue(anchor.name).toLowerCase(), stringValue(anchor.startParagraphId)]));
  for (const marker of markers) {
    const command = marker.dataset.wordPageField;
    if (command === 'PAGEREF') {
      const instruction = marker.dataset.wordFieldInstruction ?? '';
      if (/\\p(?:\s|$)/iu.test(instruction)) continue;
      const match = /^PAGEREF\s+(?:"([^"]+)"|([^\s\\]+))/iu.exec(instruction);
      const id = match && anchors.get((match[1] ?? match[2] ?? '').toLowerCase());
      if (id && pagination.paragraphs[id]) marker.textContent = pagination.paragraphs[id].label;
    } else {
      const id = marker.closest<HTMLElement>('p[data-paragraph]')?.dataset.paragraph;
      const position = id && pagination.paragraphs[id];
      if (position) marker.textContent = String(command === 'SECTION' ? position.section : position.sectionPages);
    }
  }
}

type WordPagination = ReturnType<typeof wordFieldPagination>;
type Position = WordPagination['paragraphs'][string];

const paginationPassLimit = 4;

function samePosition(a: Position | undefined, b: Position | undefined) {
  return a?.label === b?.label && a?.physical === b?.physical && a?.section === b?.section && a?.sectionPages === b?.sectionPages;
}

export async function settleWordPagination(command: Fields, initial: WordPagination, unstableSourceRows: ReadonlySet<string>,
  stableFieldIds: readonly string[], render: (candidate: Fields) => Promise<WordPagination>): Promise<Fields | undefined> {
  const paragraphs = Object.keys(initial.paragraphs).filter(id => !unstableSourceRows.has(id));
  let input = initial;
  for (let pass = 0; pass < paginationPassLimit; pass++) {
    const candidate = { ...command, pagination: input };
    const next = await render(candidate);
    if (input.count === next.count && paragraphs.every(id => samePosition(input.paragraphs[id], next.paragraphs[id]))
      && stableFieldIds.every(id => samePosition(input.fields[id], next.fields[id]))) return candidate;
    input = next;
  }
  return undefined;
}
