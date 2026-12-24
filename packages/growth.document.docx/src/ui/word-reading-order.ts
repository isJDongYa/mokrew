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
type Caption = readonly [chinese: string, english: string];

function describeTable(table: HTMLTableElement, prefix: string): void {
  const rows = [...table.rows];
  const firstData = rows.findIndex(row => !row.hasAttribute('data-word-repeat-header'));
  const count = firstData < 0 ? rows.length : firstData;
  if (!count) return;

  const thead = table.createTHead();
  thead.append(...rows.slice(0, count));
  const headersByColumn = new Map<number, string[]>();
  let headerNumber = 0;
  for (const row of thead.rows) {
    for (const cell of row.cells) {
      if (cell.tagName !== 'TH') continue;
      cell.id = prefix + '-' + ++headerNumber;
      cell.scope = 'col';
      const start = Number(cell.dataset.wordColumn);
      for (let column = start; column < start + cell.colSpan; column++) {
        const headers = headersByColumn.get(column) ?? [];
        headers.push(cell.id);
        headersByColumn.set(column, headers);
      }
    }
  }
  const data = rows.slice(count);
  if (!data.length) return;
  table.createTBody().append(...data);
  for (const row of data) {
    for (const cell of row.cells) {
      if (cell.tagName !== 'TD' || cell.getAttribute('aria-hidden') === 'true') continue;
      const start = Number(cell.dataset.wordColumn);
      const related = new Set<string>();
      for (let column = start; column < start + cell.colSpan; column++) {
        for (const id of headersByColumn.get(column) ?? []) related.add(id);
      }
      if (related.size) cell.headers = [...related].join(' ');
    }
  }
}

export function wordReadingOrder(pages: HTMLElement[], id: string, local: (caption: Caption) => string, editable = false) {
  const prefix = 'word-' + id;
  const backlinks = new Map<string, HTMLAnchorElement>();
  const destinations = new Map<HTMLAnchorElement, HTMLAnchorElement>();
  const origins = new Map<HTMLAnchorElement, HTMLAnchorElement>();
  const references: HTMLAnchorElement[] = [];
  const seenHeadings = new Set<string>();
  for (const [index, page] of pages.entries()) {
    for (const heading of page.querySelectorAll<HTMLElement>('[data-paragraph][data-word-outline-level]')) {
      const source = heading.dataset.paragraph;
      if (!source || !heading.dataset.wordOutlineLevel || seenHeadings.has(source)) continue;
      seenHeadings.add(source);
      heading.setAttribute('role', 'heading');
      heading.setAttribute('aria-level', heading.dataset.wordOutlineLevel);
    }
    const footnotes = page.querySelector<HTMLElement>('.word-page-notes');
    if (footnotes) {
      footnotes.setAttribute('role', 'region');
      footnotes.setAttribute('aria-label', local(['本页脚注', 'Footnotes on this page']));
    }
    for (const [tableIndex, table] of [...page.querySelectorAll<HTMLTableElement>('table.grid-table')].entries()) {
      describeTable(table, prefix + '-headers-' + index + '-' + tableIndex);
    }
    references.push(...page.querySelectorAll<HTMLAnchorElement>('a[data-word-note-ref][href]'));
    for (const backlink of page.querySelectorAll<HTMLAnchorElement>('a[data-word-note-back]')) {
      const key = backlink.dataset.wordNoteBack;
      const number = backlink.textContent;
      if (!key) continue;
      const isFootnote = key.startsWith('footnote:');
      const noteLabel = local(isFootnote ? ['脚注', 'Footnote'] : ['尾注', 'Endnote']) + ' ' + number;
      const entry = backlink.closest<HTMLElement>('.word-note-entry');
      if (!entry) continue;
      entry.id = prefix + '-note-' + key;
      if (isFootnote) entry.setAttribute('role', 'doc-footnote');
      else entry.setAttribute('role', 'group');
      entry.setAttribute('aria-label', noteLabel);
      backlink.id = prefix + '-backlink-' + key;
      backlink.setAttribute('role', 'doc-backlink');
      if (editable) { backlink.contentEditable = 'false'; backlink.tabIndex = 0 }
      backlink.setAttribute('aria-label', local(isFootnote ? ['返回脚注引用', 'Return to footnote reference']
        : ['返回尾注引用', 'Return to endnote reference']) + ' ' + number);
      backlinks.set(key, backlink);
    }
  }
  for (const [index, reference] of references.entries()) {
    const key = reference.dataset.wordNoteRef;
    if (!key) continue;
    const backlink = backlinks.get(key);
    const entry = backlink?.closest<HTMLElement>('.word-note-entry');
    if (!backlink || !entry) continue;
    reference.id = prefix + '-reference-' + index;
    reference.href = '#' + entry.id;
    const preview = entry.querySelector('.word-note-content')?.textContent?.trim();
    if (preview) reference.title = preview.length > 160 ? preview.slice(0, 157) + '…' : preview;
    reference.setAttribute('role', 'doc-noteref');
    if (editable) { reference.contentEditable = 'false'; reference.tabIndex = 0 }
    destinations.set(reference, backlink);
    if (origins.has(backlink)) continue;
    origins.set(backlink, reference);
    backlink.href = '#' + reference.id;
  }

  return (link: HTMLAnchorElement): HTMLAnchorElement | undefined => {
    const backlink = destinations.get(link);
    if (!backlink) return origins.get(link);
    // A repeated or secondary reference returns to the place the reader came from.
    origins.set(backlink, link);
    backlink.href = '#' + link.id;
    return backlink;
  };
}
