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
import { button } from '@mokrew/workbench/ui/elements';
import { itemAt, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

type HeadingRange = { first: number; end: number };

export function wordPaperHeadingRanges(word: Fields): Map<string, HeadingRange> {
  const blocks = records(word.blocks);
  const sections = records(word.sections);
  const result = new Map<string, HeadingRange>();
  const open: { id: string; index: number; level: number }[] = [];
  const close = (end: number) => {
    const heading = open.pop();
    if (!heading) return;
    if (end > heading.index + 1) result.set(heading.id, { first: heading.index + 1, end });
  };
  for (const section of sections.length ? sections : [{ startBlockIndex: 0, endBlockIndex: blocks.length }]) {
    const first = Number(section.startBlockIndex), end = Number(section.endBlockIndex);
    for (let index = first; index < end; index++) {
      const block = blocks[index];
      if (block?.type !== 'paragraph' || typeof block.outlineLevel !== 'number' || block.outlineLevel < 0 || block.outlineLevel >= 9 || block.parentContentControlId) continue;
      while (open.length && itemAt(open, open.length - 1).level >= block.outlineLevel) close(index);
      const id = stringValue(block.id);
      if (id) open.push({ id, index, level: block.outlineLevel });
    }
    while (open.length) close(end);
  }
  return result;
}

export function hiddenWordPaperBlocks(ranges: ReadonlyMap<string, HeadingRange>, folded: ReadonlySet<string>): Set<number> {
  const result = new Set<number>();
  for (const id of folded) {
    const range = ranges.get(id);
    if (range) for (let index = range.first; index < range.end; index++) result.add(index);
  }
  return result;
}

export function mountWordPaperFolds(pages: readonly HTMLElement[], ranges: ReadonlyMap<string, HeadingRange>,
  folded: ReadonlySet<string>, label: (caption: Caption) => string, toggle: (id: string, node: HTMLElement) => void): void {
  const seen = new Set<string>();
  for (const page of pages) for (const title of page.querySelectorAll<HTMLElement>('p[data-paragraph][data-word-outline-level]')) {
    const id = title.dataset.paragraph;
    if (!id) continue;
    const range = ranges.get(id);
    if (!range || seen.has(id) || title.closest('table, [data-word-story], .word-page-notes')) continue;
    seen.add(id);
    const closed = folded.has(id);
    const count = range.end - range.first;
    const caption = closed ? label([`展开标题下的 ${count} 个内容块`, `Expand ${count} blocks under this heading`])
      : label(['折叠标题内容', 'Collapse heading contents']);
    const disclosure = button(caption, () => toggle(id, title), closed ? 'chevron-right' : 'chevron-down', 'word-paper-heading-toggle');
    disclosure.contentEditable = 'false';
    disclosure.dataset.hint = caption;
    disclosure.dataset.wordPaperHeadingToggle = id;
    disclosure.setAttribute('aria-expanded', String(!closed));
    if (closed) disclosure.dataset.wordFoldCount = String(count);
    disclosure.addEventListener('pointerdown', event => {
      event.preventDefault();
      event.stopPropagation();
    });
    disclosure.addEventListener('pointerup', event => event.stopPropagation());
    title.dataset.wordPaperFoldHeading = '';
    title.append(disclosure);
  }
}
