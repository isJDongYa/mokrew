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
import { element } from '@mokrew/workbench/ui/elements';
import { wordFragmentStart, wordSourceOffset } from './word-paragraph-flow.js';
import { wordWrapIntervals } from './word-floating-layout.js';
import type { WordFloatingPlacement } from './word-floating-layout.js';

type Point = { node: Node; offset: number };
type Token = { end: Point; softBreak?: boolean };
type Area = { left: number; top: number; width: number; height: number };
const words = new Intl.Segmenter(undefined, { granularity: 'word' });
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

function tokensFor(paragraph: HTMLElement): Token[] {
  const result: Token[] = [];
  function visit(node: Node): void {
    if (node instanceof Text) {
      for (const { segment, index } of words.segment(node.data)) result.push({ end: { node, offset: index + segment.length } });
    } else if (node instanceof HTMLElement && (node.hasAttribute('data-word-inline-length') || node.tagName === 'BR')) {
      const parent = node.parentNode;
      if (!parent) return;
      result.push({ end: { node: parent, offset: [...parent.childNodes].indexOf(node) + 1 }, softBreak: node.tagName === 'BR' });
    } else {
      for (const child of node.childNodes) visit(child);
    }
  }
  for (const child of paragraph.childNodes) visit(child);
  return result;
}

export function planWordWrappedParagraph(paragraph: HTMLElement, probe: HTMLElement, area: Area, obstacles: readonly WordFloatingPlacement[], scale = 1) {
  const sources = obstacles.filter(item => item.anchor.wrap !== 'none'
    && item.y - item.height - item.distances.top < area.top + area.height
    && item.y + item.height * 2 + item.distances.bottom > area.top);
  if (sources.length === 0) return;
  const tokens = tokensFor(paragraph);
  if (!tokens.length) return;
  const preview = cloneWordElement(paragraph, HTMLElement);
  const scratch = cloneWordElement(paragraph, HTMLElement);
  scratch.removeAttribute('data-paragraph');
  scratch.style.width = area.width + 'px';
  const indent=paragraph.style.textIndent;
  const indentation=(parseFloat(indent)||0)*(indent.endsWith('pt')?4/3:1);
  scratch.style.textIndent = '0';
  const sample = element('span');
  Object.assign(sample.style, { display: 'inline-block', whiteSpace: 'pre', maxWidth: 'none' });
  scratch.append(sample);
  probe.append(scratch);
  const css = getComputedStyle(scratch);
  const lineHeight = Math.max(1, parseFloat(css.lineHeight) || (parseFloat(css.fontSize) || 15) * 1.2);
  const left = parseFloat(css.marginLeft) || 0;
  const right = parseFloat(css.marginRight) || 0;
  const rtl = css.direction === 'rtl';
  const range = document.createRange();
  const rootStart = { node: paragraph, offset: 0 };
  const startAt = (index: number) => tokens[index - 1]?.end ?? rootStart;
  function contents(start: number, end: number): DocumentFragment {
    const a = startAt(start);
    const b = startAt(end);
    range.setStart(a.node, a.offset);
    range.setEnd(b.node, b.offset);
    // Range.cloneContents omits the common ancestor. A slice inside a
    // single text run must retain its own typeface, language and size in
    // both the measuring probe and the painted interval.
    let content=range.cloneContents();
    const common=range.commonAncestorContainer;
    let ancestor=common instanceof Element ? common : common.parentElement;
    while(ancestor && ancestor!==paragraph) {
      const wrapper=ancestor.cloneNode(false);
      wrapper.appendChild(content);
      content=paragraph.ownerDocument.createDocumentFragment();
      content.appendChild(wrapper);
      ancestor=ancestor.parentElement;
    }
    return content;
  }
  function measure(start: number, end: number): number {
    sample.replaceChildren(contents(start, end));
    return sample.getBoundingClientRect().width / scale;
  }
  function fit(start: number, max: number, width: number) {
    let low = start;
    let high = max + 1;
    while (low + 1 < high) {
      const mid = (low + high) >>> 1;
      if (measure(start, mid) <= width + .1) low = mid;
      else high = mid;
    }
    return low;
  }
  const rows: { node: HTMLElement; end: number; carriesText: boolean }[] = [];
  let offset = 0;
  let narrowed = false;
  try {
    const blockedThrough = Math.max(...sources.map(item => item.y + item.height * 2 + item.distances.bottom));
    const rowsLimit = tokens.length + Math.max(0, Math.ceil((blockedThrough - area.top) / lineHeight)) + 1;
    for (let index = 0; offset < tokens.length && index < rowsLimit; index++) {
      const startOffset = offset;
      const y = area.top + index * lineHeight;
      const bounds = { left: area.left + left + (!index && !rtl ? indentation : 0), top: y,
        right: area.left + area.width - right - (!index && rtl ? indentation : 0), bottom: y + lineHeight };
      const intervals = wordWrapIntervals(sources, bounds);
      const rowNarrowed = intervals.length !== 1 || intervals[0]?.[0] !== bounds.left || intervals[0]?.[1] !== bounds.right;
      narrowed ||= rowNarrowed;
      const row = element('span', 'word-wrap-line');
      Object.assign(row.style, { display: 'block', position: 'relative', height: lineHeight + 'px', textIndent: '0' });
      const nextBreak = tokens.findIndex((token, i) => i >= offset && token.softBreak);
      const limit = nextBreak < 0 ? tokens.length : nextBreak;
      const free = rtl ? [...intervals].reverse() : intervals;
      for (const [intervalIndex, [from, to]] of free.entries()) {
        if (offset >= limit) break;
        let end = fit(offset, limit, to - from);
        if (end === offset && intervalIndex + 1 === free.length && !rowNarrowed) {
          const token = itemAt(tokens, offset);
          const start = startAt(offset);
          const stop = token.end;
          if (start.node === stop.node && stop.node instanceof Text) {
            const points = [...graphemes.segment(stop.node.data.slice(start.offset, stop.offset))];
            if (points.length > 1) {
              tokens.splice(offset, 0, ...points.slice(0, -1).map(({ segment, index }) => ({
                end: { node: stop.node, offset: start.offset + index + segment.length },
              })));
              end = Math.max(offset + 1, fit(offset, limit + points.length - 1, to - from));
            }
          }
          if (end === offset) end++;
        }
        if (end === offset) continue;
        const strip = element('span', 'word-wrap-interval');
        Object.assign(strip.style, { position: 'absolute', display: 'block', left: from - area.left - left + 'px',
          width: to - from + 'px', whiteSpace: 'pre', textAlign: rtl ? 'right' : 'left' });
        strip.append(contents(offset, end));
        row.append(strip);
        offset = end;
      }
      if (offset === limit && nextBreak !== -1) {
        const last = row.lastChild ?? row.appendChild(element('span'));
        last.appendChild(contents(offset, offset + 1));
        offset++;
      }
      rows.push({ node: row, end: offset, carriesText: offset > startOffset });
    }
  } finally { scratch.remove() }
  if (!narrowed || offset < tokens.length) return;
  preview.style.textIndent = '0';
  preview.dataset.wordWrapped = '';
  preview.append(...rows.map(row => row.node));
  return {
    preview,
    prefix(room: number, minimum: number, hasPrevious: boolean) {
      if (room <= 0) return;
      let count = Math.min(rows.length - 1, Math.floor((room + .05) / lineHeight));
      const tailLines = (start: number) => rows.slice(start).filter(row => row.carriesText).length;
      while (count > 0 && tailLines(count) < minimum) count--;
      const end = rows[count - 1]?.end ?? 0;
      if (!end || rows.slice(0, count).filter(row => row.carriesText).length < (hasPrevious ? minimum : 1)) return;
      const piece = cloneWordElement(preview, HTMLElement);
      piece.style.marginBottom = '0px';
      piece.dataset.wordContinues = '';
      piece.append(...rows.slice(0, count).map(row => row.node.cloneNode(true)));
      const point = startAt(end);
      const continuation = wordSourceOffset(paragraph, point);
      return {
        preview: piece,
        take() {
          range.selectNodeContents(paragraph);
          range.setEnd(point.node, point.offset);
          range.deleteContents();
          if (continuation !== wordFragmentStart(paragraph)) paragraph.dataset.wordFragmentStart = String(continuation);
          paragraph.style.marginTop = '0px';
          paragraph.style.textIndent = '0px';
          return piece;
        },
      };
    },
  };
}
