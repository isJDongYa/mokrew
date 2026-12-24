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
import { wordFragmentEnd } from './word-paragraph-flow.js';

type Measure = (entry: HTMLElement) => number;
type Split = { part?: HTMLElement; rest?: HTMLElement; height?: number };
const atomicContent = 'img, video, audio, math, svg, [id]';
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

// Use the same entry, label and paragraph geometry as a real split. Preserve
// the initial tab and formatting of the first visible grapheme. An indivisible
// first block needs its entire height before the reference can land here.
export function measureWordFootnoteStart(entry: HTMLElement, measure: Measure): number {
  const content = entry.querySelector<HTMLElement>('.word-note-content');
  const label = entry.firstElementChild;
  if (!content || !label) return measure(entry);
  const first = content.firstElementChild;
  if (!(first instanceof HTMLElement)) return measure(entry);
  const part = cloneWordElement(entry, HTMLElement);
  const body = cloneWordElement(content, HTMLElement);
  part.append(label.cloneNode(true), body);
  if (first.tagName === 'P' && !first.querySelector(atomicContent)) {
    const walker = document.createTreeWalker(first, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const node = walker.currentNode;
      if(!(node instanceof Text))continue;
      const segment = graphemes.segment(node.data).containing(node.data.search(/\S/u));
      if (!segment) continue;
      const end = segment.index + segment.segment.length;
      if (end === node.length && !walker.nextNode()) break;
      const range = document.createRange();
      range.selectNodeContents(first);
      range.setEnd(node, end);
      const prefix = cloneWordElement(first, HTMLElement);
      prefix.style.marginBottom = '0';
      prefix.append(range.cloneContents());
      body.append(prefix);
      return measure(part);
    }
  }
  body.append(first.cloneNode(true));
  return measure(part);
}

export function fitWordFootnote(entry: HTMLElement, room: number, measure: Measure): Split {
  const height = measure(entry);
  if (height <= room + .25) return { part: entry, height };
  const source = entry.querySelector<HTMLElement>('.word-note-content');
  const label = entry.firstElementChild;
  if (!source || !label) return {};
  const part = cloneWordElement(entry, HTMLElement);
  const content = cloneWordElement(source, HTMLElement);
  part.append(label.cloneNode(true), content);
  for (const block of [...source.children]) {
    content.append(block);
    if (measure(part) <= room + .25) continue;
    source.prepend(block);
    if (block instanceof HTMLElement && block.tagName === 'P') {
      const pieces = splitNoteParagraph(block, content, () => measure(part) <= room + .25);
      if (pieces) {
        const [first, rest] = pieces;
        content.append(first);
        block.replaceWith(rest);
      }
    }
    break;
  }
  if (!content.childNodes.length) return { rest: entry };
  if (!source.childNodes.length) return { part, height: measure(part) };
  markWordFootnoteContinuation(entry);
  return { part, rest: entry, height: measure(part) };
}

function splitNoteParagraph(paragraph: HTMLElement, destination: HTMLElement, fits: () => boolean): [HTMLElement, HTMLElement] | undefined {
  if (paragraph.querySelector(atomicContent)) return;
  const points: { node: Text; offset: number }[] = [];
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const node = walker.currentNode;
    if(!(node instanceof Text))continue;
    for (const { index, segment } of graphemes.segment(node.data)) points.push({ node, offset: index + segment.length });
  }
  points.pop();
  if (!points.length) return;
  const range = document.createRange();
  const prefix = cloneWordElement(paragraph, HTMLElement);
  prefix.style.marginBottom = '0';
  destination.append(prefix);
  function draw(count: number): void {
    const { node, offset } = itemAt(points, count - 1);
    range.selectNodeContents(paragraph);
    range.setEnd(node, offset);
    prefix.replaceChildren(range.cloneContents());
  }
  let low = 0;
  let high = points.length;
  while (low < high) {
    const middle = Math.ceil((low + high) / 2);
    draw(middle);
    if (fits()) low = middle;
    else high = middle - 1;
  }
  prefix.remove();
  if (!low) return;
  const offset = itemAt(points, low - 1).offset;
  const left = itemAt(points, low - 1).node.data[offset - 1];
  const right = itemAt(points, low - 1).node.data[offset];
  if (left && right && /\S/u.test(left) && /\S/u.test(right)) {
    const boundary = points.slice(Math.max(0, low - 28), low).findLastIndex(({ node, offset }) => /\s/u.test(node.data[offset - 1] ?? ''));
    if (boundary >= 0) low = Math.max(0, low - 28) + boundary + 1;
  }
  draw(low);
  const { node, offset: start } = itemAt(points, low - 1);
  range.selectNodeContents(paragraph);
  range.setStart(node, start);
  const tail = cloneWordElement(paragraph, HTMLElement);
  tail.dataset.wordFragmentStart = String(wordFragmentEnd(prefix));
  prefix.dataset.wordContinues = '';
  tail.removeAttribute('id');
  tail.removeAttribute('data-list-marker');
  tail.style.marginTop = '0';
  tail.style.textIndent = '0';
  tail.append(range.cloneContents());
  return [prefix, tail];
}

export function markWordFootnoteContinuation(entry:HTMLElement):void {
  const label = entry.firstElementChild;
  if (!label) return;
  const continuation = document.createElement('span');
  continuation.className = 'word-note-back';
  continuation.textContent = label.textContent;
  continuation.setAttribute('aria-hidden', 'true');
  continuation.style.visibility = 'hidden';
  label.replaceWith(continuation);
  entry.dataset.wordFootnoteContinuation = '';
}
