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
import { choice, finite, list, optional, shape } from '@mokrew/contracts/response-checks';
import type { WordTabStopEdit } from '../engine/docxRuntime/wordTypes.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { wordRulerMargins } from './word-ruler-margins.js';
import type { WordMarginSide, WordRulerMargin } from './word-ruler-margins.js';
import { wordRulerTable, type WordRulerTable } from './word-ruler-table.js';
import { mountWordSectionColumns, type WordSectionColumns } from './word-section-columns.js';

export type WordIndentKind = 'first' | 'hanging' | 'left' | 'right';
export type WordIndent = { value: number; base: number; direction: 'ltr' | 'rtl'; minimum?: number; maximum?: number;
  scope?: string; mixed?: boolean; preview?: (points: number) => () => void; commit: (points: number) => void };
export type WordTabStop = WordTabStopEdit;
export const isWordTabStops = list(shape<WordTabStop>({
  position: finite,
  alignment: choice('left','center','right','decimal','bar','clear','start','end','num'),
  leader: optional(choice('none','dot','hyphen','underscore','heavy','middleDot')),
}));
type WordRulerTabs = { stops: WordTabStop[]; direction: 'ltr' | 'rtl'; commit: (from: WordTabStop | undefined, to: WordTabStop | undefined) => void };
const tabKinds = [['left', '└'], ['center', '⊥'], ['right', '┘'], ['decimal', '⊥·'], ['bar', '│']] as const;

export function wordRulers(ruler: HTMLElement, center: HTMLElement, viewport: HTMLElement, page: () => HTMLElement | undefined,
  indent: (kind: WordIndentKind) => WordIndent | undefined, labels: { horizontal: string; vertical: string; indents: Record<WordIndentKind, string>;
    tabType: string; tabStop: string; tabNames: string[]; marginLimit: string; tabDelete: string },
  signal: AbortSignal, tabStops: () => WordRulerTabs | undefined,
  pageMargins: (side: WordMarginSide) => WordRulerMargin | undefined, pageMarginLabels: Record<WordMarginSide, string>,
  table?: WordRulerTable, columns?: WordSectionColumns, settings?: (kind: 'paragraph' | 'tabs', anchor: HTMLElement) => void) {
  const horizontal = element('div', 'word-ruler word-ruler-x');
  const vertical = element('div', 'word-ruler word-ruler-y');
  const xTicks = element('div', 'word-ruler-ticks');
  const yTicks = element('div', 'word-ruler-ticks');
  const tabs = element('div', 'word-ruler-tabs');
  let tabKind = 0;
  let tabMarkers: HTMLButtonElement[] = [];
  let tabSignature = '';
  let movingTab: { handle: HTMLButtonElement; target: WordRulerTabs; stop: WordTabStop; position: number; id: number; moved: boolean; x: number; y: number } | undefined;
  const tabButton = button(labels.tabType, event => {
    if (event.detail > 1) return;
    tabKind = (tabKind + 1) % tabKinds.length;
    paintTabButton();
  }, undefined, 'word-ruler-tab-type');
  tabButton.addEventListener('contextmenu', event => {
    event.preventDefault();
    settings?.('tabs', tabButton);
  }, { signal });
  tabButton.addEventListener('dblclick', event => {
    if (!settings) return;
    event.preventDefault();
    tabKind = (tabKind + tabKinds.length - 1) % tabKinds.length;
    paintTabButton();
    settings('tabs', tabButton);
  }, { signal });
  tabButton.addEventListener('keydown', event => {
    if (!event.altKey || event.key !== 'Enter' || event.isComposing || !settings) return;
    event.preventDefault();
    settings('tabs', tabButton);
  }, { signal });
  const paintTabButton = () => {
    tabButton.textContent = itemAt(tabKinds, tabKind)[1];
    const label = labels.tabType + ' · ' + labels.tabNames[tabKind];
    tabButton.title = label;
    tabButton.setAttribute('aria-label', label);
  };
  paintTabButton();
  const guide = element('div', 'word-ruler-guide');
  const measure = element('span', 'word-table-resize-value');
  guide.append(measure);
  guide.setAttribute('aria-hidden', 'true');
  for (const [node, label] of [[horizontal, labels.horizontal], [vertical, labels.vertical]] as const) {
    node.setAttribute('role', 'group');
    node.setAttribute('aria-label', label);
  }
  horizontal.append(xTicks, tabs);
  vertical.append(yTicks);
  ruler.append(horizontal, tabButton);
  center.prepend(vertical);
  const updateMargins = wordRulerMargins(horizontal, vertical, viewport, page, pageMargins, pageMarginLabels, labels.marginLimit, signal);
  const updateTable = table && wordRulerTable(horizontal, vertical, viewport, table, signal);
  const updateColumns = columns && mountWordSectionColumns(horizontal, viewport, signal, columns);
  const point = 96 / 72;
  let frame = 0, scale = 1;
  let drag: { pointer: number; start: number; current: number; target: WordIndent; handle: HTMLButtonElement; kind: WordIndentKind;
    moved: boolean; limited: boolean; painted?: number; reset?: () => void } | undefined;
  let drawnWidth = 0, drawnHeight = 0, previousScale = 0;
  const clamp = (value: number, target: WordIndent) => Math.min(target.maximum ?? 360, Math.max(target.minimum ?? -144, Math.round(value * 2) / 2));
  const direction = (target: Pick<WordIndent, 'direction'>) => target.direction === 'ltr' ? 1 : -1;
  function markers(track: HTMLElement, size: number): void {
    const fragment = document.createDocumentFragment();
    const cm = 96 * scale / 2.54;
    // Keep the unit stable as the user zooms. Thin the minor ticks and
    // labels independently when a whole centimetre is only a few pixels.
    const subdivisions=cm>=32?4:cm>=16?2:1;
    const labelsEvery=cm>=20?1:cm>=10?2:5;
    for (let index = 0; index * cm / subdivisions <= size; index++) {
      const position=index/subdivisions;
      const tick = element('span', 'word-ruler-tick', position % labelsEvery ? undefined : String(position));
      tick.style.setProperty('--word-tick-position', position * cm + 'px');
      tick.dataset.wordTick = Number.isInteger(position) ? 'cm' : Number.isInteger(position*2) ? 'half' : 'minor';
      fragment.append(tick);
    }
    track.replaceChildren(fragment);
  }
  function paintHandle(handle: HTMLButtonElement, target: WordIndent, value: number): void {
    const sheet = page();
    if (!sheet) return;
    const margin = getComputedStyle(sheet).getPropertyValue(target.direction === 'rtl' ? '--page-right' : '--page-left');
    const offset = ((parseFloat(margin) || 0) + (value + target.base) * point) * scale;
    handle.style.left = (target.direction === 'rtl' ? drawnWidth - offset : offset) + 'px';
    handle.setAttribute('aria-valuenow', String(value));
    handle.setAttribute('aria-valuemin', String(target.minimum ?? -144));
    handle.setAttribute('aria-valuemax', String(target.maximum ?? 360));
    const description = value + ' pt' + (target.scope ? ' · ' + target.scope : '');
    handle.setAttribute('aria-valuetext', description);
    handle.title = handle.getAttribute('aria-label') + ' · ' + description;
    handle.toggleAttribute('data-word-indent-mixed', target.mixed === true);
    if (drag?.handle === handle && drag.moved) {
      const box = handle.getBoundingClientRect(), viewportBox = viewport.getBoundingClientRect();
      guide.style.left = (box.left + box.width / 2) + 'px';
      guide.style.top = viewportBox.top + 'px';
      guide.style.height = viewportBox.height + 'px';
      measure.textContent = description + (drag.limited ? ' · ' + labels.marginLimit : '');
    }
  }
  const tabOrigin = (target: WordRulerTabs) => {
    const sheet = page();
    const margin = sheet && getComputedStyle(sheet).getPropertyValue(target.direction === 'rtl' ? '--page-right' : '--page-left');
    const offset = (parseFloat(margin || '') || 0) * scale;
    return target.direction === 'rtl' ? drawnWidth - offset : offset;
  };
  const fromScreen = (x: number, target: WordRulerTabs) => Math.round(
    (x - horizontal.getBoundingClientRect().left - tabOrigin(target)) / (point * scale) * direction(target) * 2) / 2;
  function paintTabs(): void {
    const target = tabStops();
    tabButton.hidden = tabs.hidden = !target;
    if (!target) return;
    const key = JSON.stringify(target.stops);
    if (!movingTab && key !== tabSignature) {
      tabSignature = key;
      tabMarkers = target.stops.map((stop, index) => {
        const marker = button(labels.tabStop + ' ' + stop.position + ' pt', () => {}, undefined, 'word-ruler-tab-stop');
        marker.textContent = tabKinds.find(([kind]) => kind === stop.alignment)?.[1] ?? tabKinds[0][1];
        marker.dataset.wordTabIndex = String(index);
        marker.addEventListener('keydown', event => {
          const current = tabStops();
          const value = current?.stops[index];
          if (!current || !value || event.isComposing) return;
          if (event.key === 'Delete' || event.key === 'Backspace') {
            event.preventDefault();
            current.commit(value, undefined);
          } else if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
            event.preventDefault();
            const delta = (event.key === 'ArrowRight' ? 1 : -1) * direction(current);
            current.commit(value, { ...value, position: Math.max(0, value.position + delta) });
          }
        }, { signal });
        return marker;
      });
      tabs.replaceChildren(...tabMarkers);
    }
    for (const [index, node] of tabMarkers.entries()) {
      const stop = target.stops[index];
      if (stop && node !== movingTab?.handle) {
        node.style.left = tabOrigin(target) + stop.position * point * scale * direction(target) + 'px';
      }
    }
  }
  function sync(): void {
    frame = 0;
    const sheet = page();
    const visible = !ruler.hidden && Boolean(sheet?.offsetWidth);
    horizontal.hidden = vertical.hidden = !visible;
    if (!sheet || !visible) return;
    if (drag?.moved && drag.painted !== drag.current) {
      drag.reset?.();
      const reset = drag.target.preview?.(drag.current);
      if (reset) drag.reset=reset;
      else delete drag.reset;
      drag.painted = drag.current;
    }
    const bounds = sheet.getBoundingClientRect();
    const track = ruler.getBoundingClientRect();
    const column = center.getBoundingClientRect();
    scale = bounds.width / Math.max(1, sheet.offsetWidth);
    horizontal.style.left = bounds.left - track.left + 'px';
    horizontal.style.width = bounds.width + 'px';
    vertical.style.top = bounds.top - column.top + 'px';
    vertical.style.height = bounds.height + 'px';
    if (drawnWidth !== bounds.width || drawnHeight !== bounds.height || previousScale !== scale) {
      markers(xTicks, bounds.width);
      markers(yTicks, bounds.height);
      drawnWidth = bounds.width;
      drawnHeight = bounds.height;
      previousScale = scale;
    }
    for (const [kind, handle] of handles) {
      const target = drag?.kind === kind ? drag.target : indent(kind);
      handle.hidden = !target;
      if (target) paintHandle(handle, target, drag?.kind === kind ? drag.current : target.value);
    }
    paintTabs();
    updateMargins(scale);
    updateTable?.();
    updateColumns?.();
  }
  const update = () => { if (!frame && !signal.aborted) frame = requestAnimationFrame(sync) };
  function finish(): typeof drag {
    const active = drag;
    drag = undefined;
    active?.reset?.();
    guide.remove();
    if (active?.handle.hasPointerCapture(active.pointer)) active.handle.releasePointerCapture(active.pointer);
    update();
    return active;
  }

  const handles = (['first','hanging','left','right'] as const).map(kind => {
    const label = labels.indents[kind];
    const handle = button(label, () => {}, undefined, 'word-indent-handle');
    handle.textContent = '';
    handle.setAttribute('role', 'slider');
    handle.dataset.wordIndent = kind;
    horizontal.append(handle);
    if (kind === 'left' && settings) {
      const open = (event: Event) => {
        event.preventDefault();
        settings('paragraph', handle);
      };
      handle.addEventListener('dblclick', open, { signal });
      handle.addEventListener('contextmenu', open, { signal });
      handle.addEventListener('keydown', event => { if (event.key === 'Enter' && !event.isComposing) open(event) }, { signal });
    }
    handle.addEventListener('pointerdown', event => {
      const target = indent(kind);
      if (!target || drag || event.button !== 0) return;
      event.preventDefault();
      handle.focus({ preventScroll: true });
      drag = { pointer: event.pointerId, start: event.clientX, current: target.value, target, handle, kind, moved: false, limited: false };
    }, { signal });
    handle.addEventListener('lostpointercapture', () => { if (drag?.handle === handle) finish() }, { signal });
    handle.addEventListener('keydown', event => {
      const target = indent(kind);
      if (!target || event.isComposing || !['ArrowLeft', 'ArrowRight'].includes(event.key)) return;
      event.preventDefault();
      const change = (event.key === 'ArrowRight' ? 1 : -1) * direction(target);
      target.commit(clamp(target.value + change * (event.shiftKey ? 6 : 1), target));
    }, { signal });
    return [kind, handle] as const;
  });
  horizontal.addEventListener('pointerdown', event => {
    if (event.button !== 0 || drag || movingTab || !(event.target instanceof HTMLElement)) return;
    const current = tabStops();
    if (!current || event.target.closest('.word-indent-handle,.word-ruler-tab-type,.word-ruler-margin,.word-section-ruler-divider')) return;
    const marker = event.target.closest<HTMLButtonElement>('[data-word-tab-index]');
    const stop = marker && current.stops[Number(marker.dataset.wordTabIndex)];
    event.preventDefault();
    if (marker && stop) {
      movingTab = { handle: marker, target: current, stop, position: stop.position, id: event.pointerId, moved: false, x: event.clientX, y: event.clientY };
    } else {
      const position = fromScreen(event.clientX, current);
      if (position >= 0 && position <= 1584) current.commit(undefined, { position, alignment: itemAt(tabKinds, tabKind)[0] });
    }
  }, { signal });
  const outsideTabs = (y: number, bar = horizontal.getBoundingClientRect()) => y > bar.bottom + 16 || y < bar.top - 16;
  window.addEventListener('pointermove', event => {
    const tab = movingTab;
    if (tab?.id !== event.pointerId) return;
    if (!tab.moved) {
      if (Math.hypot(event.clientX - tab.x, event.clientY - tab.y) < 4) return;
      tab.moved = true;
      tab.handle.setPointerCapture(event.pointerId);
      viewport.append(guide);
    }
    tab.position = Math.max(0, Math.min(1584, fromScreen(event.clientX, tab.target)));
    const left = tabOrigin(tab.target) + tab.position * point * scale * direction(tab.target);
    tab.handle.style.left = left + 'px';
    const bar = horizontal.getBoundingClientRect(), scroll = viewport.getBoundingClientRect();
    Object.assign(guide.style, { left: bar.left + left + 'px', top: scroll.top + 'px', height: scroll.height + 'px' });
    const removing = outsideTabs(event.clientY, bar);
    guide.toggleAttribute('data-word-tab-delete', removing);
    measure.textContent = removing ? labels.tabDelete : tab.position + ' pt';
  }, { signal, capture: true });
  function cancelTab() {
    const tab = movingTab;
    movingTab = undefined;
    if (!tab) return;
    guide.remove();
    guide.removeAttribute('data-word-tab-delete');
    if (tab.handle.hasPointerCapture(tab.id)) tab.handle.releasePointerCapture(tab.id);
    tab.handle.style.left = tabOrigin(tab.target) + tab.stop.position * point * scale * direction(tab.target) + 'px';
    update();
    return tab;
  }
  window.addEventListener('pointerup', event => {
    if (movingTab?.id !== event.pointerId) return;
    const tab = cancelTab();
    const outside = outsideTabs(event.clientY);
    if (tab?.moved && (outside || tab.position !== tab.stop.position)) tab.target.commit(tab.stop,
      outside ? undefined : { ...tab.stop, position: tab.position });
  }, { signal, capture: true });
  window.addEventListener('pointermove', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    const change = event.clientX - drag.start;
    if (!drag.moved) {
      if (Math.abs(change) < 4) return;
      drag.moved = true;
      drag.handle.setPointerCapture(event.pointerId);
      viewport.append(guide);
    }
    const desired = drag.target.value + change / (scale * point) * direction(drag.target);
    drag.current = clamp(desired, drag.target);
    drag.limited = Math.abs(drag.current - desired) > .26;
    update();
  }, { signal, capture: true });
  window.addEventListener('pointerup', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    const active = finish();
    if (active && active.current !== active.target.value) active.target.commit(active.current);
  }, { signal, capture: true });
  window.addEventListener('pointercancel', finish, { signal });
  window.addEventListener('blur', finish, { signal });
  window.addEventListener('keydown', event => {
    if ((!drag && !movingTab) || event.isComposing || event.key !== 'Escape') return;
    event.preventDefault();
    event.stopPropagation();
    finish();
    cancelTab();
  }, { signal, capture: true });
  window.addEventListener('pointercancel', cancelTab, { signal });
  window.addEventListener('blur', cancelTab, { signal });
  viewport.addEventListener('scroll', update, { signal, passive: true });
  viewport.ownerDocument.addEventListener('selectionchange', () => {
    const selection = viewport.ownerDocument.getSelection();
    if (!ruler.hidden && viewport.contains(selection?.anchorNode ?? null)) update();
  }, { signal });
  const observer = new ResizeObserver(update);
  observer.observe(viewport);
  observer.observe(ruler);
  signal.addEventListener('abort', () => {
    finish();
    cancelTab();
    observer.disconnect();
    cancelAnimationFrame(frame);
    horizontal.remove();
    vertical.remove();
    tabButton.remove();
  }, { once: true });
  update();
  return update;
}
