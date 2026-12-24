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
import { cloneWordElement } from '../../word-dom.js';
import { itemAt } from '@mokrew/contracts/field-values';
type Point = { node: Node; offset: number };
type Inline = { node: Text | HTMLElement; length: number };
export type WordInlinePictureBoundary = { id: string; side: 'before' | 'after' };

function inlineParts(root: Node): Inline[] {
  const parts: Inline[] = [];
  function collect(node: Node): void {
    if (node instanceof Text) {
      if (node.length) parts.push({ node, length: node.length });
    } else if (node instanceof HTMLElement && (node !== root && node.hasAttribute('data-word-inline-length') || node.tagName === 'BR')) {
      parts.push({ node, length: Number(node.dataset.wordInlineLength) || 0 });
    } else {
      for (const child of node.childNodes) collect(child);
    }
  }
  collect(root);
  return parts;
}

const sourceLength = (root: Node) => inlineParts(root).reduce((length, part) => length + part.length, 0);
const inlinePictures = '[data-word-picture][data-word-inline-length="0"]:not([data-word-floating-anchor])';
export const wordFragmentStart = (paragraph: HTMLElement) => Number(paragraph.dataset.wordFragmentStart) || 0;
export const wordFragmentEnd = (paragraph: HTMLElement) => wordFragmentStart(paragraph) + sourceLength(paragraph);

export function wordSourceOffset(paragraph: HTMLElement, point: Point): number {
  const range = document.createRange();
  range.selectNodeContents(paragraph);
  const atomic = (point.node instanceof Element ? point.node : point.node.parentElement)?.closest('[data-word-inline-length]');
  if (atomic && atomic !== paragraph && paragraph.contains(atomic)) {
    // Chromium can leave the caret inside the tab's one-character text node.
    // Its trailing edge must map past the tab, including after a soft break.
    if (atomic.hasAttribute('data-word-tab') && point.offset > 0) range.setEndAfter(atomic);
    else range.setEndBefore(atomic);
  } else range.setEnd(point.node, point.offset);
  return wordFragmentStart(paragraph) + sourceLength(range.cloneContents());
}

function edge(node: Node, after: boolean): Point {
  const parent = node.parentNode;
  if (!parent) return { node, offset: 0 };
  return { node: parent, offset: Array.from(parent.childNodes).findIndex(child => child === node) + Number(after) };
}

export function wordInlinePictureBoundary(paragraph: HTMLElement, point: Point, offset: number): WordInlinePictureBoundary | undefined {
  if (!paragraph.querySelector(inlinePictures)) return;
  const caret = document.createRange();
  caret.setStart(point.node, point.offset);
  caret.collapse(true);
  let previous: WordInlinePictureBoundary | undefined;
  for (const picture of paragraph.querySelectorAll<HTMLElement>(inlinePictures)) {
    const id = picture.dataset.wordPicture;
    if (!id) continue;
    const left = edge(picture, false);
    if (wordSourceOffset(paragraph, left) !== offset) continue;
    const boundary = document.createRange();
    boundary.setStart(left.node, left.offset);
    boundary.collapse(true);
    if (caret.compareBoundaryPoints(Range.START_TO_START, boundary) <= 0) return { id, side: 'before' };
    previous = { id, side: 'after' };
  }
  return previous;
}

export function wordTextPoint(paragraph: HTMLElement, offset: number, boundary?: WordInlinePictureBoundary): Point {
  if (boundary) {
    const picture = paragraph.querySelector<HTMLElement>(inlinePictures + '[data-word-picture="' + CSS.escape(boundary.id) + '"]');
    if (picture) return edge(picture, boundary.side === 'after');
  }
  let remaining = Math.max(0, offset - wordFragmentStart(paragraph));
  let last: Point = { node: paragraph, offset: 0 };
  for (const { node, length } of inlineParts(paragraph)) {
    if (node instanceof Text) {
      if (remaining <= length) return { node, offset: remaining };
      last = { node, offset: length };
    } else {
      if (length && remaining <= length) return edge(node, remaining > 0);
      last = edge(node, true);
    }
    remaining -= length;
  }
  return last;
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

// Determine a break with the same inline layout, widow and orphan rules the reader uses.
// A wide gap makes overflow columns distinguishable even when a line hangs into its margin.
export function planWordParagraphSplit(paragraph: HTMLElement, probe: HTMLElement, width: number, room: number, lines: number, hasPreviousContent: boolean) {
  if (room <= 0) return;
  const columns = document.createElement('div');
  const gap = Math.max(width, 1024);
  const occupied = hasPreviousContent && lines > 1 ? 1 : 0;
  Object.assign(columns.style, { width: width + 'px', height: room + occupied + 'px', columnCount: '1',
    columnGap: gap + 'px', columnFill: 'auto', direction: 'ltr' });
  if (occupied) {
    const preceding = document.createElement('div');
    preceding.style.height = occupied + 'px';
    columns.append(preceding);
  }
  const savedMargins = [paragraph.style.marginTop, paragraph.style.marginBottom] as const;
  const savedWidows = [paragraph.style.widows, paragraph.style.orphans] as const;
  paragraph.style.marginTop = paragraph.style.marginBottom = '0px';
  paragraph.style.widows = paragraph.style.orphans = String(lines);
  columns.append(paragraph);
  probe.append(columns);
  let boundary: Point | undefined;
  try {
    const limit = columns.getBoundingClientRect().left + width + gap / 2;
    const fragments = [...paragraph.getClientRects()];
    if (fragments.length < 2 || itemAt(fragments, 0).left >= limit) return;
    const range = document.createRange();
    for (const { node } of inlineParts(paragraph)) {
      if (!(node instanceof Text)) {
        if (node.getBoundingClientRect().left >= limit) { boundary = edge(node, false); break }
        continue;
      }
      range.selectNodeContents(node);
      if (![...range.getClientRects()].some(rect => rect.left >= limit)) continue;
      const segments = [...graphemes.segment(node.data)];
      let low = 0;
      let high = segments.length;
      while (low < high) {
        const middle = Math.floor((low + high) / 2);
        const { index, segment } = itemAt(segments, middle);
        range.setStart(node, index);
        range.setEnd(node, index + segment.length);
        if ([...range.getClientRects()].some(rect => rect.left >= limit)) high = middle;
        else low = middle + 1;
      }
      if (low < segments.length) { boundary = { node, offset: itemAt(segments, low).index }; break }
    }
  } finally {
    columns.remove();
    paragraph.style.marginTop = savedMargins[0];
    paragraph.style.marginBottom = savedMargins[1];
    paragraph.style.widows = savedWidows[0];
    paragraph.style.orphans = savedWidows[1];
  }
  if (!boundary) return;
  const end = boundary;
  const range = document.createRange();
  function prefixRange(): Range {
    range.selectNodeContents(paragraph);
    range.setEnd(end.node, end.offset);
    return range;
  }
  const part = cloneWordElement(paragraph, HTMLElement);
  part.style.marginBottom = '0px';
  part.dataset.wordContinues = '';
  part.append(prefixRange().cloneContents());
  if (!inlineParts(part).length) return;
  const continuation = wordFragmentEnd(part);
  return {
    preview: part,
    take() {
      part.replaceChildren(prefixRange().extractContents());
      markWordContinuation(paragraph,continuation);
      return part;
    },
  };
}

export function markWordContinuation(paragraph:HTMLElement, continuation:number):void {
  paragraph.dataset.wordFragmentStart = String(continuation);
  paragraph.removeAttribute('data-list-marker');
  for (const name of ['hard-break-before', 'hard-break-paragraph', 'hard-break-ordinal', 'section-break-before']) {
    paragraph.removeAttribute('data-word-' + name);
  }
  paragraph.style.marginTop = '0px';
  paragraph.style.textIndent = '0px';
}
