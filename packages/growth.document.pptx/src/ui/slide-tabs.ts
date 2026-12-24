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
import { numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

type Stop = { position: number; alignment: string };
type Tab = { marker: HTMLSpanElement; following: Text[] };
export type SlideTabLayout = () => void;

const defaultTabPoints = 72;
const measuredFont = ['font-family', 'font-size', 'font-style', 'font-weight', 'font-stretch', 'font-variant-caps',
  'font-kerning', 'font-feature-settings', 'font-variation-settings', 'word-spacing', 'letter-spacing', 'text-transform'];

export function prepareSlideTabs(line: HTMLElement, paragraph: Fields,
  pointSize: (points: number) => string): SlideTabLayout | undefined {
  if (!line.textContent?.includes('\t')) return;
  const authoredInterval = numeric(paragraph.defaultTabSize);
  const interval = authoredInterval > 0 ? authoredInterval : defaultTabPoints;
  line.style.tabSize = pointSize(interval);
  const stops: Stop[] = records(paragraph.tabStops).flatMap(stop => typeof stop.position === 'number' && Number.isFinite(stop.position)
    ? [{ position: stop.position, alignment: stringValue(stop.alignment) || 'left' }] : []);
  if (!stops.length) return;

  const document = line.ownerDocument;
  const source = document.createTreeWalker(line, NodeFilter.SHOW_TEXT);
  const texts: Text[] = [];
  for (let node = source.nextNode(); node instanceof Text; node = source.nextNode()) texts.push(node);
  const tabs: Tab[] = [];
  let following: Text[] | undefined;
  for (const node of texts) {
    if (!/[\t\n]/u.test(node.data)) {
      following?.push(node);
      continue;
    }
    const contents = document.createDocumentFragment();
    for (const piece of node.data.split(/([\t\n])/u)) {
      if (!piece) continue;
      if (piece === '\t') {
        const marker = document.createElement('span');
        marker.dataset.slideTab = '';
        marker.textContent = '\t';
        Object.assign(marker.style, { display: 'inline-block', inlineSize: '0px',
          overflow: 'clip', whiteSpace: 'pre', tabSize: '0', textIndent: '0', letterSpacing: '0' });
        following = [];
        tabs.push({ marker, following });
        contents.append(marker);
      } else {
        const token = document.createTextNode(piece);
        contents.append(token);
        if (piece === '\n') following = undefined;
        else following?.push(token);
      }
    }
    node.replaceWith(contents);
  }

  // offsetLeft/offsetTop are in the original paragraph space, even inside rotated shapes.
  line.style.position = 'relative';
  const meter = document.createElement('span');
  Object.assign(meter.style, { position: 'absolute', inset: '0 auto auto 0', inlineSize: 'max-content',
    visibility: 'hidden', whiteSpace: 'pre', textIndent: '0', pointerEvents: 'none' });
  const separator = decimalSeparator(line.lang);

  return () => {
    const style = getComputedStyle(line);
    const vertical = style.writingMode !== 'horizontal-tb';
    const reversed = style.direction === 'rtl';
    const extent = vertical ? line.clientHeight : line.clientWidth;
    if (!extent) return;
    line.append(meter);
    try {
      meter.style.inlineSize = pointSize(72);
      const pixelPerPoint = parseFloat(getComputedStyle(meter).inlineSize) / 72;
      if (!Number.isFinite(pixelPerPoint) || pixelPerPoint <= 0) return;
      meter.style.inlineSize = 'max-content';
      const length = (points: number) => points * pixelPerPoint;
      const authored = stops.map(stop => ({
        alignment: stop.alignment, cursor: reversed ? extent - length(stop.position) : length(stop.position),
      })).sort((a, b) => a.cursor - b.cursor);
      const step = length(interval);
      for (const { marker } of tabs) marker.style.inlineSize = '0px';
      for (const tab of tabs) {
        const { marker } = tab;
        const position = () => {
          const offset = vertical ? marker.offsetTop : marker.offsetLeft;
          const width = parseFloat(marker.style.inlineSize) || 0;
          return { cursor: reversed ? extent - offset - width : offset, block: vertical ? marker.offsetLeft : marker.offsetTop };
        };
        const place = (cursor: number) => {
          const stop = authored.find(stop => stop.cursor > cursor + .5);
          const target = stop?.cursor ?? (Math.floor((cursor + .5) / step) + 1) * step;
          const align = stop?.alignment ?? (reversed ? 'right' : 'left');
          const anchor = followingAnchor(tab.following, align, reversed, separator, meter);
          marker.style.inlineSize = Math.max(0, target - cursor - anchor) + 'px';
        };
        const start = position();
        place(start.cursor);
        const placed = position();
        if (placed.block !== start.block) {
          // If the tab itself wrapped, use the new line's tab origin.
          place(placed.cursor);
        }
      }
    } finally { meter.remove() }
  };
}

function decimalSeparator(language: string): string {
  try {
    return new Intl.NumberFormat(language || undefined).formatToParts(1.2).find(part => part.type === 'decimal')?.value ?? '.';
  } catch { return '.' }
}

function followingAnchor(parts: readonly Text[], alignment: string, reversed: boolean, separator: string, meter: HTMLElement): number {
  if (alignment === (reversed ? 'right' : 'left') || !parts.length) return 0;
  const following = parts.map(part => part.data).join('');
  const decimal = following.indexOf(separator);
  const measure = (count: number): number => {
    meter.replaceChildren();
    for (const part of parts) {
      if (!part.parentElement || count <= 0) break;
      const style = getComputedStyle(part.parentElement);
      const copy = meter.ownerDocument.createElement('span');
      for (const property of measuredFont) copy.style.setProperty(property, style.getPropertyValue(property));
      copy.textContent = part.data.slice(0, count);
      meter.append(copy);
      count -= part.length;
    }
    return parseFloat(getComputedStyle(meter).inlineSize) || 0;
  };
  const width = measure(following.length);
  if (alignment === 'decimal' && decimal !== -1) {
    return reversed ? width - measure(decimal + separator.length) : measure(decimal);
  }
  return alignment === 'center' ? width / 2 : width;
}
