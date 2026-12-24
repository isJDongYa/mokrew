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
import { measureScaledWordText, trimWordLineStarts } from './word-typography-layout.js';
import { optionalField, itemAt, numeric, object, records, type Fields } from '@mokrew/contracts/field-values';

type Stop = { position: number; alignment: string; leader?: string };
type TabLayout = { stops: Stop[]; distance: number; separator: string };
type TextSlice = { source: Text; value: string };
type InlineStyle = { css: string; leader?: string };
const pt = (value: number) => value * 4 / 3;
const tabsIn = (root: HTMLElement) => [...root.querySelectorAll<HTMLElement>('[data-word-tab]')];

function readLayout(paragraph: HTMLElement): TabLayout {
  const parsed: unknown = JSON.parse(paragraph.dataset.wordTabLayout ?? '');
  const layout = object(parsed);
  return { stops: readStops(layout.stops), distance: numeric(layout.distance) || 36,
    separator: typeof layout.separator === 'string' ? layout.separator : '.' };
}
function readStops(value: unknown): Stop[] {
  return records(value).flatMap(stop => typeof stop.alignment === 'string'
    && typeof stop.position === 'number' && Number.isFinite(stop.position) ? [{ position: stop.position, alignment: stop.alignment,
      ...(typeof stop.leader === 'string' ? { leader: stop.leader } : {}) }] : []);
}

export function prepareWordTabs(paragraph: HTMLElement, format: Fields, settings: Fields): void {
  const stops = readStops(format.tabStops);
  const hanging = numeric(format.hangingIndent);
  const hangingStop = numeric(format.bidi === true ? format.rightIndent : format.leftIndent);
  if (hanging > 0 && !stops.some(stop => stop.position === hangingStop)) stops.push({ position: hangingStop, alignment: 'start' });
  if (!paragraph.textContent?.includes('\t') && !stops.some(stop => stop.alignment === 'bar')) return;
  const recorded = object(object(settings.settings).values).decimalSymbol;
  const containing = typeof recorded === 'string' && Array.from(recorded).length === 1 ? recorded : '.';
  paragraph.dataset.wordTabLayout = JSON.stringify({ stops: [...stops].sort((a, b) => a.position - b.position),
    distance: numeric(settings.defaultTabStop) || 36, separator: containing } satisfies TabLayout);
  const source = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  const tokens: Text[] = [];
  while (source.nextNode()) {
    const token = source.currentNode;
    if (!(token instanceof Text) || !token.data.includes('\t')) continue;
    const atomic = token.parentElement?.closest('[data-word-inline-length]');
    // A TOC result owns its tab as a field run. Lay out that tab while keeping
    // the source length on the field, so selection still treats it as one run.
    if (!atomic || atomic.matches('[data-word-field-id]:not([data-word-field-code])')) tokens.push(token);
  }
  for (const token of tokens) {
    const pieces = token.data.split('\t');
    const children: Node[] = [document.createTextNode(itemAt(pieces, 0))];
    for (const piece of pieces.slice(1)) {
      const tab = document.createElement('span');
      tab.textContent = '\t';
      tab.dataset.wordTab = '';
      if (!token.parentElement?.closest('[data-word-field-id]')) tab.dataset.wordInlineLength = '1';
      Object.assign(tab.style, { display: 'inline-block', width: '0px', height: '0px', whiteSpace: 'pre',
        overflow: 'hidden', fontSize: '0px', lineHeight: '0', textIndent: '0', letterSpacing: '0', verticalAlign: 'baseline' });
      children.push(tab);
      if (piece) children.push(document.createTextNode(piece));
    }
    token.replaceWith(...children);
  }
}

export function layoutWordTabs(root: HTMLElement): void {
  // One scan per layout pass, including when there are no special runs.
  const scaled: HTMLElement[] = [], fields: HTMLElement[] = [], leading: HTMLElement[] = [];
  const paragraphs: HTMLElement[] = root.hasAttribute('data-word-tab-layout') ? [root] : [];
  for (const item of root.querySelectorAll<HTMLElement>('[data-word-scale],[data-word-advance-x],[data-word-tab-layout],.word-leading-punctuation')) {
    if (item.classList.contains('word-leading-punctuation')) leading.push(item);
    if (item.hasAttribute('data-word-scale')) scaled.push(item);
    if (item.hasAttribute('data-word-advance-x')) fields.push(item);
    if (item.hasAttribute('data-word-tab-layout')) paragraphs.push(item);
  }
  if (scaled.length) measureScaledWordText(scaled);
  if (fields.length) layoutWordAdvancePositions(fields);
  if (leading.length) trimWordLineStarts(leading);
  for (const paragraph of paragraphs) {
    const layout = readLayout(paragraph);
    const tabs = tabsIn(paragraph);
    if (!tabs.length) continue;
    const direction = getComputedStyle(paragraph).direction;
    const rtl = direction === 'rtl';
    const style = getComputedStyle(paragraph);
    const bounds = paragraph.getBoundingClientRect();
    const origin = rtl ? bounds.right + (parseFloat(style.marginRight) || 0) : bounds.left - (parseFloat(style.marginLeft) || 0);
    for (const tab of tabs) { tab.style.width = '0px'; tab.style.height = '0px' }
    for (const [index, tab] of tabs.entries()) {
      const caret = () => {
        const rect = tab.getBoundingClientRect();
        return { x: rtl ? origin - rect.right : rect.left - origin, y: rect.bottom };
      };
      const start = caret();
      const rule = tab.closest<HTMLElement>('[data-word-positional-tab]');
      const next = layout.stops.find(stop => stop.alignment !== 'bar' && stop.alignment !== 'clear' && pt(stop.position) > start.x + .05);
      const interval = Math.max(1, pt(layout.distance));
      let stop: Stop = next ?? { position: Math.ceil((start.x + .05) / interval) * interval * 3 / 4, alignment: 'start' };
      if (rule) {
        // A positional tab follows the live text area, independently of the paragraph's tab grid.
        const indent = rule.dataset.wordTabRelativeTo === 'indent';
        const left = bounds.left - (indent ? 0 : parseFloat(style.marginLeft) || 0);
        const right = bounds.right + (indent ? 0 : parseFloat(style.marginRight) || 0);
        const side = rule.dataset.wordPositionalTab;
        const target = side === 'center' ? (left + right) / 2 : side === 'right' ? right : left;
        const alignment = side === 'center' ? 'center' : (side === 'right') !== rtl ? 'end' : 'start';
        stop = { position: (rtl ? origin - target : target - origin) * 3 / 4, alignment, ...optionalField('leader', rule.dataset.wordTabFill) };
      }
      const anchor = followingAnchor(paragraph, tab, tabs[index + 1], stop, layout.separator);
      // Print preview applies fractional CSS zoom after pagination. At the
      // right edge a rounding difference can send the page number to the
      // next line. Reserve one CSS pixel only for a field's trailing tab.
      const edge = rtl ? origin - bounds.left : bounds.right - origin;
      const trailing = index === tabs.length - 1 && (stop.alignment === 'right' || stop.alignment === 'end')
        && Math.abs(pt(stop.position) - edge) <= 1 && tab.closest('[data-word-field-id]');
      const target = pt(stop.position) - (trailing ? 1 : 0);
      tab.style.width = Math.max(0, target - start.x - anchor) + 'px';
      const placed = caret();
      if (placed.y > start.y + 1) {
        const width = parseFloat(tab.style.width);
        const relocated = rtl ? placed.x + width : placed.x;
        tab.style.width = Math.max(0, target - relocated - anchor) + 'px';
      }
      paintLeader(tab, stop.leader);
    }
  }
}

function layoutWordAdvancePositions(fields: HTMLElement[]): void {
  for (const target of fields) target.style.marginInlineStart = '';
  for (const target of fields) {
    const paragraph = target.closest('p');
    const first = target.getClientRects()[0];
    if (!paragraph || !first) continue;
    const style = getComputedStyle(paragraph);
    const bounds = paragraph.getBoundingClientRect();
    const left = bounds.left - (parseFloat(style.marginLeft) || 0);
    const requested = left + pt(Number(target.dataset.wordAdvanceX));
    if (!Number.isFinite(requested)) continue;
    const shift = requested - first.left;
    target.style.marginInlineStart = (style.direction === 'rtl' ? -shift : shift) + 'px';
  }
}

function followingAnchor(paragraph: HTMLElement, tab: HTMLElement, next: HTMLElement | undefined, stop: Stop, separator: string): number {
  if (!['right', 'end', 'decimal', 'center'].includes(stop.alignment)) return 0;
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  const text: TextSlice[] = [];
  for (let node = walker.nextNode(); node instanceof Text; node = walker.nextNode()) {
    if(!(node instanceof Text))continue;
    if (tab.contains(node) || !(tab.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_FOLLOWING)) continue;
    if (next && (next.contains(node) || next.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_FOLLOWING)) break;
    const lineEnd = node.data.indexOf('\n');
    const value = lineEnd < 0 ? node.data : node.data.slice(0, lineEnd);
    if (value) text.push({ source: node, value });
    if (lineEnd >= 0) break;
  }
  const full = text.map(item => item.value).join('');
  if (!full) return 0;
  const firstNumber = /\p{Nd}+/u.exec(full);
  const decimal = full.indexOf(separator);
  let count = stop.alignment !== 'decimal' ? full.length : decimal >= 0 ? decimal
    : firstNumber ? firstNumber.index + firstNumber[0].length : full.length;
  if (!count) return 0;
  const meter = document.createElement('span');
  Object.assign(meter.style, { position: 'absolute', visibility: 'hidden', whiteSpace: 'pre', width: 'max-content',
    left: '0px', top: '0px', textIndent: '0', maxWidth: 'none' });
  for (const item of text) {
    if (count <= 0) break;
    if (!item.source.parentElement) continue;
    const style = getComputedStyle(item.source.parentElement);
    const piece = document.createElement('span');
    for (const property of ['font-family', 'font-size', 'font-style', 'font-weight', 'font-stretch', 'font-variant-caps',
      'font-kerning', 'word-spacing', 'letter-spacing', 'text-transform']) piece.style.setProperty(property, style.getPropertyValue(property));
    piece.textContent = item.value.slice(0, count);
    meter.append(piece);
    count -= item.value.length;
  }
  paragraph.append(meter);
  const width = meter.getBoundingClientRect().width;
  meter.remove();
  return stop.alignment === 'center' ? width / 2 : width;
}

function paintLeader(tab: HTMLElement, leader?: string): void {
  tab.dataset.wordTabLeader = leader ?? 'none';
  tab.style.borderBottom = '';
  tab.style.backgroundImage = '';
  if (leader === 'dot' || leader === 'hyphen') tab.style.borderBottom = `1px ${leader === 'dot' ? 'dotted' : 'dashed'} currentColor`;
  if (leader === 'underscore' || leader === 'heavy') tab.style.borderBottom = `${leader === 'heavy' ? 2 : 1}px solid currentColor`;
  if (leader === 'middleDot') {
    tab.style.height = '4px';
    tab.style.backgroundImage = 'radial-gradient(circle closest-side, currentColor 65%, transparent 75%)';
    tab.style.backgroundSize = '4px 4px';
  }
}

// The reflow cache retains physical line advances. Reapply the corresponding
// inline styles when the same paragraph is rendered into a fresh DOM tree.
const measuredSpans=(root:HTMLElement)=>
  [...root.querySelectorAll<HTMLElement>('[data-word-tab],.word-leading-punctuation')];

export function captureWordInlineStyles(root:HTMLElement):InlineStyle[] {
  return measuredSpans(root).map(span=>({css:span.style.cssText,...optionalField('leader', span.dataset.wordTabLeader)}));
}

export function restoreWordInlineStyles(root:HTMLElement, styles:readonly InlineStyle[]):void {
  if (!styles.length) return;
  for (const [index,span] of measuredSpans(root).entries()) {
    const style=styles[index];
    if (!style) continue;
    span.style.cssText=style.css;
    if (style.leader!==undefined) span.dataset.wordTabLeader=style.leader;
  }
}

export function paintWordTabBars(root: HTMLElement): void {
  for (const paragraph of root.querySelectorAll<HTMLElement>('p[data-word-tab-layout]')) {
    const { stops } = readLayout(paragraph);
    for (const tab of stops) if (tab.alignment === 'bar') {
      const indent = parseFloat(paragraph.style[paragraph.dir === 'rtl' ? 'marginRight' : 'marginLeft']) || 0;
      const line = document.createElement('span');
      line.setAttribute('aria-hidden', 'true');
      line.dataset.wordTabBar = '';
      Object.assign(line.style, { position: 'absolute', pointerEvents: 'none', insetBlock: '0',
        insetInlineStart: pt(tab.position) - pt(indent) + 'px', borderInlineStart: '.75pt solid currentColor' });
      paragraph.style.position = 'relative';
      paragraph.append(line);
    }
  }
}
