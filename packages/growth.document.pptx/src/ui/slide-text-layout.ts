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
import { slideFramePainter, readSlideFrame } from './slide-author-frames.js';
import { refreshSlideFonts } from './slide-typography.js';
import { solvePptxTextFit } from '@mokrew/pptx-shared/pptx-text-fit';
import type { Fields } from '@mokrew/contracts/field-values';
import { type SlideTabLayout } from './slide-tabs.js';
import { setSlideInlineSelection, slideInlineSelection } from './slide-inline-text.js';

export const slideTextAutofits = [
  ['none', ['不自动适应', 'Do not autofit']],
  ['text-autofit', ['缩小文字以适应', 'Shrink text to fit']],
  ['shape-autofit', ['调整形状大小以适应', 'Resize shape to fit text']],
] as const;

const textWritingModes: Record<string, [string, string]> = {
  horizontal: ['horizontal-tb','mixed'],
  vertical: ['sideways-rl','mixed'],
  'vertical-270': ['sideways-lr','mixed'],
  'east-asian-vertical': ['vertical-rl','mixed'],
  'mongolian-vertical': ['vertical-lr','mixed'],
  'word-art-vertical': ['vertical-lr','upright'],
  'word-art-vertical-rtl': ['vertical-rl','upright'],
};
const bodyAnchors: Record<string, string> = {
  bottom: 'safe end', middle: 'safe center', justified: 'space-between', distributed: 'space-evenly',
};

export function configureSlideTextBox(box: HTMLElement, layout: Fields, pointSize: (value: number) => string) {
  const direction = typeof layout.vertical === 'string' && Object.hasOwn(textWritingModes,layout.vertical) ? layout.vertical : 'horizontal';
  const [writingMode, orientation] = textWritingModes[direction] ?? ['horizontal-tb', 'mixed'];
  const columns = typeof layout.columns === 'number' && Number.isInteger(layout.columns) ? Math.max(1, Math.min(16, layout.columns)) : 1;
  const verticalColumns = columns > 1 && direction !== 'horizontal';
  const anchor = typeof layout.anchor === 'string' ? bodyAnchors[layout.anchor] : undefined;
  box.dataset.slideTextDirection = direction;
  box.dataset.slideTextFit = typeof layout.overflow === 'string' ? layout.overflow : 'none';
  box.style.writingMode = verticalColumns ? 'horizontal-tb' : writingMode;
  box.style.textOrientation = orientation;
  if (anchor && !verticalColumns) box.style.justifyContent = anchor;
  if (columns > 1) {
    box.style.columnGap = pointSize(typeof layout.columnSpacing === 'number' ? layout.columnSpacing : 0);
    box.dir = layout.rightToLeftColumns === true ? 'rtl' : 'ltr';
    if (verticalColumns) {
      box.style.display = 'grid';
      box.style.gridTemplateColumns = `repeat(${columns}, minmax(0, 1fr))`;
      box.style.gridTemplateRows = 'minmax(0, 1fr)';
    } else {
      box.style.display = 'block';
      box.style.columnCount = String(columns);
      box.style.columnFill = 'auto';
    }
  }
  box.style.overflowX = layout.horizontalOverflow === 'overflow' ? 'visible' : 'clip';
  box.style.overflowY = layout.verticalOverflow === 'overflow' ? 'visible' : 'clip';
  box.style.whiteSpace = layout.wrap === 'none' ? 'pre' : 'pre-wrap';
  const scale = layout.overflow === 'text-autofit' && typeof layout.fontScale === 'number'
    ? Math.max(.01, Math.min(1, layout.fontScale / 100)) : 1;
  const reduction = layout.overflow === 'text-autofit' && typeof layout.lineSpaceReduction === 'number'
    ? Math.max(0, Math.min(1, layout.lineSpaceReduction / 100)) : 0;
  box.style.setProperty('--slide-text-scale', String(scale));
  box.style.setProperty('--slide-line-scale', String(1 - reduction));
  return {
    scale,
    direction,
    columns,
    verticalColumns,
    writingMode,
    orientation,
    anchor,
    fontSize: (value: number) => `calc(${pointSize(value)} * var(--slide-text-scale, 1))`,
  };
}

export function fitSlideTextBox(box: HTMLElement, shape: HTMLElement, layout: Fields,
  configured: ReturnType<typeof configureSlideTextBox>, showClipping?: (clipped: boolean) => void, signal?: AbortSignal,
  paragraphTabs: ReadonlyMap<Element, SlideTabLayout> = new Map<Element, SlideTabLayout>(), measured?: unknown, source = '') {
  let pending:Promise<unknown>|undefined;
  const initialFrame = readSlideFrame(measured);
  let frame=initialFrame;
  const makePainter=()=>frame?.lines?.length && source ? slideFramePainter(box,shape,frame,source) : undefined;
  let paint=makePainter();
  const horizontal = configured.direction === 'horizontal';
  const blockMinimum = horizontal ? 'minHeight' : 'minWidth';
  const sizing = layout.overflow === 'shape-autofit';
  const shrinking = layout.overflow === 'text-autofit';
  const initialScale = configured.scale;
  const columns = configured.verticalColumns ? Array.from({ length: configured.columns }, () => {
    const column = box.ownerDocument.createElement('div');
    column.className = 'slide-text-column';
    column.dir = 'ltr';
    column.style.writingMode = configured.writingMode;
    column.style.textOrientation = configured.orientation;
    if (configured.anchor) column.style.justifyContent = configured.anchor;
    return column;
  }) : [];
  let deferredColumns = columns.length > 0;
  function flowColumns() {
    if (!deferredColumns) return;
    const paragraphs = [...box.querySelectorAll('.slide-text-paragraph')];
    // Unassigned paragraphs would create implicit grid rows and change the column sizes.
    if (columns[0]?.parentElement !== box) box.replaceChildren(...columns);
    let index = 0;
    for (const column of columns) column.replaceChildren();
    for (const paragraph of paragraphs) {
      const current = itemAt(columns, index);
      current.append(paragraph);
      const arrangeTabs = paragraphTabs.get(paragraph);
      arrangeTabs?.();
      if (current.scrollWidth > current.clientWidth + 1 && index + 1 < columns.length && current.childElementCount > 1) {
        itemAt(columns, ++index).append(paragraph);
        arrangeTabs?.();
      }
    }
    deferredColumns = false;
  }
  const geometry = () => {
    flowColumns();
    if (!columns.length) for (const arrangeTabs of paragraphTabs.values()) arrangeTabs();
    return {
      x: Math.max(box.scrollWidth - box.clientWidth, ...columns.map(column => column.scrollWidth - column.clientWidth)),
      y: Math.max(box.scrollHeight - box.clientHeight, ...columns.map(column => column.scrollHeight - column.clientHeight)),
    };
  };
  const exceeds = ({ x, y } = geometry()) => x > 1 || y > 1;
  const scale = (value: number) => {
    box.style.setProperty('--slide-text-scale', String(value));
    deferredColumns = columns.length > 0;
  };
  const check = () => {
    if (pending || !box.clientWidth || !box.clientHeight || box.hasAttribute('data-slide-text-composing')
      || box.querySelector(':scope > .document-inline-input')) return;
    const selection = box.hasAttribute('data-slide-inline-editor') ? slideInlineSelection(box) : undefined;
    const wasMeasured = box.dataset.slideTextOwner==='engine';
    if (frame && paint?.paint()) {
      if (selection && !wasMeasured) setSlideInlineSelection(box,selection);
      box.toggleAttribute('data-slide-fit-exhausted',frame.exhausted);
      box.toggleAttribute('data-slide-text-clipped',frame.clipped);
      showClipping?.(frame.clipped);
      return;
    }
    if (wasMeasured && selection) setSlideInlineSelection(box,selection);
    deferredColumns = columns.length > 0;
    if (shrinking) {
      const prior = box.style.getPropertyValue('--slide-text-scale');
      const exhausted = box.hasAttribute('data-slide-fit-exhausted');
      const clipped = box.hasAttribute('data-slide-text-clipped');
      const groups = columns.length ? [box, ...columns].map(n=>[n,[...n.childNodes]] as const) : [];
      const tabs = paragraphTabs.size ? [...box.querySelectorAll<HTMLElement>('[data-slide-tab]')].map(
        tab=>[tab,tab.style.cssText] as const) : [];
      try {
        const solution = solvePptxTextFit(initialScale, candidate => {
          scale(candidate);
          return geometry();
        }, size => !exceeds(size), configured.columns > 1 || !horizontal);
        // The last trial may be too big. Reflow the winning candidate before
        // publishing positions, clipping and the logical caret.
        scale(solution.scale);
        const {x,y}=geometry();
        const cut = x > 1 && layout.horizontalOverflow !== 'overflow'
          || y > 1 && layout.verticalOverflow !== 'overflow';
        box.toggleAttribute('data-slide-fit-exhausted', solution.exhausted);
        box.toggleAttribute('data-slide-text-clipped', cut);
        box.removeAttribute('data-slide-fit-unavailable');
        showClipping?.(cut);
      } catch (error) {
        box.style.setProperty('--slide-text-scale', prior);
        for (const [group,children] of groups) group.replaceChildren(...children);
        for (const [tab,css] of tabs) tab.style.cssText=css;
        box.toggleAttribute('data-slide-fit-exhausted', exhausted);
        box.toggleAttribute('data-slide-text-clipped', clipped);
        box.setAttribute('data-slide-fit-unavailable','');
        showClipping?.(clipped);
        deferredColumns = columns.length > 0;
        box.dispatchEvent(new CustomEvent('slide-text-measure-error',{detail:error}));
      } finally {
        if (selection && columns.length) setSlideInlineSelection(box,selection);
      }
      return;
    } else if (sizing) {
      shape.style[blockMinimum] = '';
      // More block extent lets multi-column text return from excess columns.
      for (let attempt = 0; attempt < 6 && exceeds(); attempt++) {
        const available = horizontal ? box.clientHeight : box.clientWidth;
        const { x, y } = geometry();
        const needed = available + (horizontal ? y : x);
        const inlineOverflow = horizontal ? x : y;
        if (needed <= available + 1 && !(configured.columns > 1 && inlineOverflow > 1)) break;
        shape.style[blockMinimum] = Math.ceil(Math.max(needed, available * 1.25)) + 'px';
        deferredColumns = columns.length > 0;
      }
    }
    const { x, y } = geometry();
    const clipped = x > 1 && layout.horizontalOverflow !== 'overflow'
      || y > 1 && layout.verticalOverflow !== 'overflow';
    box.toggleAttribute('data-slide-text-clipped', clipped);
    showClipping?.(clipped);
    if (selection) setSlideInlineSelection(box, selection);
  };
  if (measured) box.addEventListener('slide-resize-frame', event=>{
    const selection=box.hasAttribute('data-slide-inline-editor') ? slideInlineSelection(box) : undefined;
    pending=undefined;
    paint?.clear();
    frame=('detail' in event ? readSlideFrame(event.detail) : undefined) ?? initialFrame;
    paint=makePainter();
    check();
    if (selection) setSlideInlineSelection(box,selection);
  },signal ? { signal } : undefined);
  box.addEventListener('slide-text-layout', check, signal ? { signal } : undefined);
  observeSlideTextLayout(box, check, signal, sizing ? shape.parentElement : undefined);

  // Restore the single logical run before patching its text. Keep the last
  // confirmed scale while the engine measures the candidate revision.
  return (content:string, probe?:Promise<unknown>, restore=false)=>{
    paint?.clear();
    source=content;
    pending=probe;
    frame=restore ? initialFrame : undefined;
    paint=makePainter();
    if (!probe) return;
    const accept=(data?:unknown)=>{
      if (pending!==probe || signal?.aborted || !box.isConnected) return;
      pending=undefined;
      frame=readSlideFrame(data);
      paint=makePainter();
      check();
    };
    void probe.then(accept,()=>accept());
  };
}

// One font observer per document. A font can be requested long after the
// first ready promise resolved. Wait for a complete face load before reflow.
const fontObservers = new WeakMap<Document,Set<WeakRef<() => void>>>();
function watchSlideFonts(doc:Document, schedule:()=>void) {
  let callbacks=fontObservers.get(doc);
  if (!callbacks) {
    const listeners=new Set<WeakRef<()=>void>>();
    fontObservers.set(doc,listeners);
    callbacks=listeners;
    const refresh=()=>{
      for (const weak of listeners) {
        const notify=weak.deref();
        if (notify) notify();
        else listeners.delete(weak);
      }
    };
    doc.fonts.addEventListener('loadingdone',refresh);
    doc.fonts.addEventListener('loadingerror',refresh);
  }
  const entry=new WeakRef(schedule);
  callbacks.add(entry);
  // The observer's disconnect hook keeps the callback alive for its
  // lifetime. The document itself never retains abandoned thumbnails.
  return ()=>{ if(entry.deref()===schedule) callbacks.delete(entry) };
}

export function observeSlideTextLayout(root: HTMLElement, check: () => void, signal?: AbortSignal, parent?: HTMLElement | null): void {
  let pending = 0;
  const update = () => {
    pending = 0;
    if (!root.isConnected || signal?.aborted) { observer.disconnect(); stopFonts(); return }
    check();
  };
  const schedule = () => { if (!pending && !signal?.aborted) pending = requestAnimationFrame(update) };
  const onFonts=()=>{ if (!signal?.aborted && root.isConnected) refreshSlideFonts(root); schedule() };
  const stopFonts=watchSlideFonts(root.ownerDocument,onFonts);
  const observer = new ResizeObserver(schedule);
  observer.observe(root);
  if (parent) observer.observe(parent);
  // Reading FontFaceSet.ready can force layout. Finish inserting this batch
  // of slide shapes first, then observe the fonts used by the completed DOM.
  // Keep the initial frame and the follow-up when web fonts finish loading.
  queueMicrotask(() => {
    if (!signal?.aborted) void root.ownerDocument.fonts.ready.then(schedule);
  });
  signal?.addEventListener('abort', () => { observer.disconnect(); stopFonts(); cancelAnimationFrame(pending) }, { once: true });
  schedule();
}

function alphabetical(value: number, alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'): string {
  let label = '';
  while (value > 0) {
    value--;
    label = alphabet[value % alphabet.length] + label;
    value = Math.floor(value / alphabet.length);
  }
  return label;
}

function roman(value: number): string {
  if (value >= 4000) return String(value);
  let result = '';
  for (const [number, glyph] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
    [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
    result += glyph.repeat(Math.floor(value / number));
    value %= number;
  }
  return result;
}

function eastAsian(value: number): string {
  const digits = '零一二三四五六七八九';
  const places = ' 十百千万';
  const decimal = String(value);
  let result = '';
  let zero = false;
  for (const [index, digit] of [...decimal].entries()) {
    const place = decimal.length - index - 1;
    if (digit === '0') { zero = Boolean(result); continue }
    if (zero) result += digits[0];
    if (!(index === 0 && digit === '1' && place === 1)) result += digits[Number(digit)];
    if (place) result += places[place];
    zero = false;
  }
  return result;
}

export function slideNumberLabel(type: string, value: number): string {
  let label = String(value);
  if (type.startsWith('alpha')) label = alphabetical(value);
  if (type.startsWith('roman')) label = roman(value);
  if (type.startsWith('ea1') && value <= 99999) label = eastAsian(value);
  if (type === 'arabicDbPlain') return label.replace(/\d/g, digit => String.fromCharCode(0xff10 + Number(digit)));
  if (type === 'arabicDbPeriod' && value <= 20) return String.fromCharCode(0x2487 + value);
  if (type.startsWith('circleNum') && value <= 10) {
    return String.fromCharCode((type === 'circleNumWdBlackPlain' ? 0x2775 : 0x245f) + value);
  }
  if (type === 'arabic1Minus') label = alphabetical(value, 'أبتثجحخدذرزسشصضطظعغفقكلمنهوي');
  if (type === 'arabic2Minus') label = alphabetical(value, 'أبجدهوزحطيكلمنسعفصقرشتثخذضظغ');
  if (type === 'hebrew2Minus') label = alphabetical(value, 'אבגדהוזחטיכלמנסעפצקרשת');
  if (type.startsWith('thaiAlpha')) label = alphabetical(value, 'กขคฆงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ');
  if (type.startsWith('hindiAlpha')) label = alphabetical(value, type.startsWith('hindiAlpha1') ? 'कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह' : 'अआइईउऊऋएऐओऔ');
  if (type.startsWith('thaiNum') || type.startsWith('hindiNum')) {
    const start = type.startsWith('thaiNum') ? 0x0e50 : 0x0966;
    label = label.replace(/\d/g, digit => String.fromCharCode(start + Number(digit)));
  }
  if (type.includes('Lc')) label = label.toLowerCase();
  if (type.endsWith('ParenBoth')) return '(' + label + ')';
  if (type.endsWith('ParenR')) return label + ')';
  if (type.endsWith('Minus')) return label + '-';
  if (type === 'ea1JpnChsDbPeriod') return label + '．';
  if (type.startsWith('ea1') && type.endsWith('Period')) return label + '、';
  if (type.endsWith('Plain')) return label;
  return label + '.';
}
