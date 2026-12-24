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
import { itemAt } from '@mokrew/contracts/field-values';
import { cloneWordElement } from './word-dom.js';
import { element } from '@mokrew/workbench/ui/elements';
import { wordFloatingPlacement, type WordFloatingPlacement } from './word/render/word-floating-layout.js';
import { planWordWrappedParagraph } from './word/render/word-wrapped-paragraph.js';

export function wordFloatingWrapPreview() {
  let restore: (() => void) | undefined;
  let previous: { frame: HTMLElement; x: number; y: number; wrap?: string } | undefined;
  function clear(): void {
    restore?.();
    restore = undefined;
    previous = undefined;
  }
  function paint(frame: HTMLElement, position: { x: number; y: number; wrap?: string }): void {
    if (previous?.frame === frame && previous.wrap === position.wrap
      && Math.hypot(previous.x - position.x, previous.y - position.y) < .5) return;
    clear();
    const original = wordFloatingPlacement(frame);
    const sheet = frame.closest<HTMLElement>('.office-page');
    if (!original || !sheet) return;
    const bounds = sheet.getBoundingClientRect();
    const scale = bounds.width / sheet.offsetWidth;
    if (!(scale > 0)) return;
    const dx = position.x - original.x, dy = position.y - original.y;
    const moved = { ...original, ...position, outline: original.outline.map(point => ({ x: point.x + dx, y: point.y + dy })),
      anchor: { ...original.anchor, wrap: position.wrap ?? original.anchor.wrap } };
    if (original.anchor.wrap === 'none' && moved.anchor.wrap === 'none') return;
    previous = { frame, ...position };
    const placed = [...sheet.querySelectorAll<HTMLElement>('[data-word-floating-anchor]')]
      .map(node => node === frame ? moved : wordFloatingPlacement(node))
      .filter((item): item is WordFloatingPlacement => !!item && item.anchor.wrap !== 'none');
    const near = (item: WordFloatingPlacement, area: { left: number; right: number; top: number; bottom: number }) =>
      (item.anchor.wrap === 'top-bottom'
        || item.x - item.distances.left < area.right && item.x + item.width + item.distances.right > area.left)
      && item.y - item.distances.top < area.bottom && item.y + item.height + item.distances.bottom > area.top;
    const layer = element('div', 'word-floating-wrap-preview');
    layer.setAttribute('aria-hidden', 'true');
    layer.inert = true;
    layer.contentEditable = 'false';
    const hidden: HTMLElement[] = [];
    const columns = Array.from(sheet.querySelectorAll<HTMLElement>(':scope > .word-section-flow > .word-column')).map(column => {
      const box = column.getBoundingClientRect();
      return { left: (box.left - bounds.left) / scale, top: (box.top - bounds.top) / scale,
        width: box.width / scale, bottom: (box.bottom - bounds.top) / scale, sources: [column],
        copy: () => cloneWordElement(column, HTMLElement, true) };
    });
    // A single-column section uses the page itself as its flow container.
    const body = Array.from(sheet.querySelectorAll<HTMLElement>(':scope > p, :scope > table:not([data-word-floating-anchor])'));
    if (body.length) {
      const style = getComputedStyle(sheet);
      const left = parseFloat(style.paddingLeft), top = parseFloat(style.paddingTop);
      const width = sheet.offsetWidth - left - parseFloat(style.paddingRight);
      const bottom = (itemAt(body,body.length-1).getBoundingClientRect().bottom - bounds.top) / scale;
      columns.unshift({ left, top, width, bottom, sources: body, copy: () => {
        const copy = element('div', 'word-column');
        copy.append(...body.map(block => block.cloneNode(true)));
        return copy;
      } });
    }
    for (const column of columns) {
      const { left, top, width, bottom } = column;
      const area = { left, top, right: left + width, bottom };
      if (!near(original, area) && !near(moved, area)) continue;
      const copy = column.copy();
      Object.assign(copy.style, { position: 'absolute', margin: '0', left: left + 'px', top: top + 'px', width: width + 'px' });
      layer.append(copy);
      if (!layer.isConnected) sheet.append(layer);
      for (const paragraph of Array.from(copy.children)) {
        if (!(paragraph instanceof HTMLElement) || paragraph.tagName !== 'P') continue;
        if (paragraph.hasAttribute('data-word-wrapped')) {
          const nodes = [...paragraph.querySelectorAll<HTMLElement>(':scope > .word-wrap-line > span')].flatMap(interval =>
            [...interval.childNodes]);
          if (!nodes.length) continue;
          paragraph.removeAttribute('data-word-wrapped');
          paragraph.replaceChildren(...nodes);
        }
        const line = paragraph.getBoundingClientRect();
        const origin = (line.top - bounds.top) / scale;
        const shape = planWordWrappedParagraph(paragraph, copy, { left, top: origin, width, height: line.height / scale }, placed, scale);
        if (shape) paragraph.replaceWith(shape.preview);
      }
      // The ghost is visual. Native editing and navigation retain their real nodes during the gesture.
      for (const node of copy.querySelectorAll<HTMLElement>('[id], [data-paragraph], [data-word-table], [data-word-cell], [data-word-row], [data-word-picture], [data-word-graphic], [data-word-group-member], [data-word-floating-origin]')) {
        for (const name of ['id', 'data-paragraph', 'data-word-table', 'data-word-cell', 'data-word-row', 'data-word-picture',
          'data-word-graphic', 'data-word-group-member', 'data-word-floating-origin']) node.removeAttribute(name);
      }
      for (const source of column.sources) source.dataset.wordWrapPreviewSource = '';
      hidden.push(...column.sources);
    }
    restore = () => {
      for (const column of hidden) delete column.dataset.wordWrapPreviewSource;
      layer.remove();
    };
  }
  return { paint, clear };
}
