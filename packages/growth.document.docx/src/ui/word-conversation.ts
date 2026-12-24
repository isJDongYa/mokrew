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
import { optionalField } from '@mokrew/contracts/field-values';
import type { OfficeAnchor } from '@mokrew/contracts/references';
import type { WordSelection } from './word-workbench.js';
import type { createWordReview } from './word-review.js';
import { wordFragmentStart, wordFragmentEnd, wordSourceOffset, wordTextPoint } from './word/render/word-paragraph-flow.js';

type Anchor = Extract<OfficeAnchor, { format: 'docx' }>;

export function wordConversationAnchor(target: Element, documentRoot: HTMLElement, selectionState: WordSelection,
  projection: ReturnType<typeof createWordReview>['projection']): Anchor | undefined {
  let anchor: Anchor;
  const selection = window.getSelection();
  const point = (node: Node | null, offset: number) => {
    const paragraph = (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>('[data-paragraph]');
    return paragraph?.dataset.paragraph && documentRoot.contains(paragraph) && node
      ? { paragraphId: paragraph.dataset.paragraph, offset: wordSourceOffset(paragraph, { node, offset }) } : undefined;
  };
  const range = selection?.rangeCount && !selection.isCollapsed ? selection.getRangeAt(0) : undefined;
  const start = range && point(range.startContainer, range.startOffset);
  const end = range && point(range.endContainer, range.endOffset);
  const table = target.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
  const cells = selectionState.cellRange;
  const selected = target.closest<HTMLElement>('[data-word-picture],[data-word-graphic],[data-word-cell],[data-paragraph]');
  const node = selected && (selected.dataset.wordPicture || selected.dataset.wordGraphic || selected.dataset.wordCell || selected.dataset.paragraph);
  if (start && end) {
    anchor = { format: 'docx', start, end };
  } else if (cells && table === selectionState.table?.id) {
    anchor = { format: 'docx', ...optionalField('tableId', table), nodes: [cells.startCellId, cells.endCellId] };
  } else if (node) {
    anchor = { format: 'docx', nodes: [node], ...optionalField('tableId', table) };
  } else return;
  if (projection !== 'markup') anchor.reviewMode = projection;
  return anchor;
}

export function revealWordAnchor(anchor: Anchor, documentRoot: HTMLElement, openPage?: (page: number) => void): HTMLElement | undefined {
  const fragment = (point: NonNullable<typeof anchor.start>, end = false) => {
    const nodes = [...documentRoot.querySelectorAll<HTMLElement>(`[data-paragraph="${CSS.escape(point.paragraphId)}"]`)];
    return nodes.find(node => point.offset >= wordFragmentStart(node) && (point.offset < wordFragmentEnd(node) || end && point.offset === wordFragmentEnd(node)))
      ?? nodes.at(-1);
  };
  const start = anchor.start && fragment(anchor.start);
  const end = anchor.end && fragment(anchor.end, true);
  const ids = anchor.nodes ?? [];
  const node = start ?? [...documentRoot.querySelectorAll<HTMLElement>('[data-paragraph],[data-word-cell],[data-word-picture],[data-word-graphic]')]
    .find(item => [item.dataset.paragraph, item.dataset.wordCell, item.dataset.wordPicture, item.dataset.wordGraphic].some(id => id && ids.includes(id)));
  if (!node) return;
  const page = Number(node.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
  if (page) openPage?.(page);
  node.scrollIntoView({ block: 'nearest' });
  if (start && end && anchor.start && anchor.end) {
    const a = wordTextPoint(start, anchor.start.offset), b = wordTextPoint(end, anchor.end.offset);
    window.getSelection()?.setBaseAndExtent(a.node, a.offset, b.node, b.offset);
  }
  return node;
}
