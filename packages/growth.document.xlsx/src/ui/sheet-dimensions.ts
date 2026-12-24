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
import type { SingleEdit, SpreadsheetEdit } from './sheet-workbench.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { sheetColumn, sheetColumnPixels, sheetColumnWidth, sheetRowPixels, sheetRowPoints, type SheetLayout } from '@mokrew/document/sheet-layout';
import { element } from '@mokrew/workbench/ui/elements';

export type SheetAxis = 'row' | 'column';
export type SheetAxisCommand = (command: SpreadsheetEdit) => Promise<void>;

// Width input uses the stored character units. Inverting rounded pixels
// loses precision and can shrink a column when the user just confirms.
export function sheetColumnFieldWidth(layout: SheetLayout = {}, column?: number): number {
  const range = column === undefined ? undefined : layout.columns?.find(item => item.min <= column && column <= item.max);
  if (range?.hidden) return 0;
  return range?.width ?? layout.defaultColumnWidth
    ?? Math.floor(((layout.baseColumnWidth ?? 8) + 5 / (layout.columnDigitWidth ?? 7)) * 256) / 256;
}

export function sheetAxisFit(sheetId: string, axis: SheetAxis, min: number, max: number): SingleEdit {
  return { kind: axis === 'column' ? 'sheet.autoFitColumns' : 'sheet.autoFitRows', sheetId, min, max };
}

type RowVisibility = { kind: 'sheet.setRowProperties'; sheetId: string; row: number; hidden: boolean };
type AxisVisibility = RowVisibility
  | { kind: 'sheet.setColumnProperties'; sheetId: string; min: number; max: number; hidden: boolean }
  | { kind: 'document.batch'; commands: RowVisibility[] };

export function sheetAxisVisibility(sheetId: string, axis: SheetAxis, min: number, max: number, hidden: boolean): AxisVisibility {
  if (axis === 'column') return { kind: 'sheet.setColumnProperties', sheetId, min, max, hidden };
  if (min === max) return { kind: 'sheet.setRowProperties', sheetId, row: min, hidden };
  if (max - min + 1 > 1_000) throw new RangeError('一次最多调整 1000 行 / Select up to 1000 rows at a time');
  return { kind: 'document.batch', commands: Array.from({ length: max - min + 1 }, (_, index) => ({
    kind: 'sheet.setRowProperties', sheetId, row: min + index, hidden,
  })) };
}

export type SheetAxisSpan = { min: number; max: number };

export function sheetAxisSizes(sheetId: string, axis: SheetAxis, spans: readonly SheetAxisSpan[], size: number, hide = false): SpreadsheetEdit {
  const count = spans.reduce((total, span) => total + span.max - span.min + 1, 0);
  if (axis === 'row' && count > 1_000) throw new RangeError('一次最多调整 1000 行 / Select up to 1000 rows at a time');
  const commands = spans.flatMap<SingleEdit>(({min,max}) => axis === 'column'
    ? [{ kind: 'sheet.setColumnProperties', sheetId, min, max, ...(hide ? {hidden:true} : {width:size,bestFit:false}) }]
    : Array.from({ length:max-min+1 }, (_, offset) => ({ kind:'sheet.setRowProperties', sheetId, row:min+offset,
      ...(hide ? {hidden:true} : {height:size}) })));
  return commands.length === 1 ? itemAt(commands, 0) : { kind:'document.batch', commands };
}

export function sheetDimensionDrag(grid: HTMLElement, signal: AbortSignal, language: string, commit: (command: () => SpreadsheetEdit) => void) {
  const guide = element('div', 'worksheet-resize-guide');
  const readout = element('output','worksheet-resize-readout');
  guide.append(readout);
  guide.hidden = true;
  grid.append(guide);
  const zh = language.startsWith('zh');
  const number = new Intl.NumberFormat(language,{maximumFractionDigits:2});

  type Resize = { sheetId: string; axis: SheetAxis; index: number; initialSize: number; digitWidth: number; density:number;
    pointer: number; point: number; zoom: number; scale: number; boundary: number; direction: number; size: number; fit: () => void; active: boolean;
    spans: readonly SheetAxisSpan[]; scope: string };
  let drag: Resize | undefined;
  let preview:HTMLElement|undefined;
  let previousClick: { axis: SheetAxis; index: number; sheetId: string; time: number } | undefined;
  function showSize({ axis, initialSize, digitWidth, density, size, direction, boundary, scale, scope }: Resize): void {
    guide.dataset.axis = axis;
    guide.hidden = false;
    const horizontal = axis === 'column';
    const where = boundary + direction * (size - initialSize) * scale;
    guide.style[horizontal ? 'left' : 'top'] = where + 'px';
    if(drag?.active&&preview){
      const sizeProperty=horizontal?'width':'height';
      const delta=direction*(size-initialSize);
      preview.style[sizeProperty]=size+'px';
      for(let sibling=preview.nextElementSibling;sibling instanceof HTMLElement;sibling=sibling.nextElementSibling){
        if(sibling.hasAttribute('data-axis'))sibling.style.translate=horizontal?delta+'px 0':'0 '+delta+'px';
      }
    }
    guide.toggleAttribute('data-flip-readout',where > (horizontal ? grid.clientWidth - 140 : grid.clientHeight - 25));
    const measurement = horizontal ? number.format(sheetColumnWidth(size*density,digitWidth)) + (zh ? ' 字符' : ' char')
      : number.format(sheetRowPoints(size)) + (zh ? ' 磅' : ' pt');
    readout.value = scope + ' · ' + (size === 0 ? (zh ? '隐藏' : 'Hide') : measurement);
  }
  function update(event: PointerEvent): void {
    if (!drag || event.pointerId !== drag.pointer) return;
    const { axis, digitWidth, initialSize, point, zoom, direction, density } = drag;
    const position = axis === 'column' ? event.clientX : event.clientY;
    if (!drag.active) {
      if (Math.abs(position - point) < 3) return;
      drag.active = true;
      if (event.type === 'pointermove' && event.buttons) grid.setPointerCapture(event.pointerId);
    }
    const maximum = axis === 'column' ? sheetColumnPixels(255, digitWidth)/density : sheetRowPixels(409.5);
    const size = initialSize + Math.round(direction * (position - point) * density / zoom) / density;
    drag.size = size <= 2 && size < initialSize ? 0 : Math.max(1, Math.min(maximum, size));
    showSize(drag);
  }
  function clear(): Resize | undefined {
    const previous = drag;
    drag = undefined;
    guide.hidden = true;
    if(preview&&previous){
      delete preview.dataset.resizing;
      preview.style[previous.axis==='column'?'width':'height']=previous.initialSize+'px';
      for(let sibling=preview.nextElementSibling;sibling instanceof HTMLElement;sibling=sibling.nextElementSibling){
        if(sibling.hasAttribute('data-axis'))sibling.style.removeProperty('translate');
      }
      preview=undefined;
    }
    if (previous && grid.hasPointerCapture(previous.pointer)) grid.releasePointerCapture(previous.pointer);
    return previous;
  }
  window.addEventListener('pointermove', update, { signal });
  window.addEventListener('pointerup', event => {
    if (event.pointerId !== drag?.pointer) return;
    update(event);
    const finished = clear();
    if (!finished) return;
    const { sheetId, axis, index, size, digitWidth, density } = finished;
    if (!finished.active) {
      if (previousClick?.axis === axis && previousClick.index === index && previousClick.sheetId === sheetId
          && event.timeStamp - previousClick.time < 500) {
        previousClick = undefined;
        finished.fit();
      } else previousClick = { axis, index, sheetId, time: event.timeStamp };
      return;
    }
    previousClick = undefined;
    if (size === finished.initialSize) return;
    commit(() => sheetAxisSizes(sheetId, axis, finished.spans,
      axis === 'column' ? sheetColumnWidth(size*density, digitWidth) : sheetRowPoints(size),size === 0));
  }, { signal });
  const cancel = (event: PointerEvent) => { if (event.pointerId === drag?.pointer) clear() };
  window.addEventListener('pointercancel', cancel, { signal });
  grid.addEventListener('lostpointercapture', cancel, { signal });
  window.addEventListener('keydown', event => {
    if (drag && event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      clear();
    }
  }, { capture: true, signal });
  signal.addEventListener('abort', clear, { once: true });

  return function grip(label: string, header: HTMLElement, sheetId: string, axis: SheetAxis, index: number,
    initialSize: number, nextSize: number, digitWidth: number, fit: () => void, spans: () => readonly SheetAxisSpan[], density=1): HTMLElement {
    const handle = element('span', 'worksheet-heading-resize');
    handle.setAttribute('role', 'separator');
    handle.setAttribute('aria-orientation', axis === 'column' ? 'vertical' : 'horizontal');
    handle.setAttribute('aria-label', label);
    handle.style.setProperty('--sheet-resize-near',initialSize/2+'px');
    handle.style.setProperty('--sheet-resize-far',nextSize/2+'px');
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0 || drag) return;
      event.preventDefault();
      event.stopPropagation();
      const zoom = header.getBoundingClientRect()[axis === 'column' ? 'width' : 'height'] / Math.max(1, initialSize) || 1;
      const horizontal = axis === 'column';
      const direction = horizontal && grid.dir === 'rtl' ? -1 : 1;
      const box = header.getBoundingClientRect();
      const origin = grid.getBoundingClientRect();
      const gridScale = origin.width/grid.offsetWidth || 1;
      const boundary = (horizontal ? (direction < 0 ? box.left : box.right) - origin.left : box.bottom - origin.top) / gridScale;
      const ranges = spans();
      const caption = horizontal ? sheetColumn : String;
      preview = header;
      preview.dataset.resizing = '';
      drag = { sheetId, axis, index, initialSize, digitWidth, density, fit, pointer: event.pointerId, direction,
        point: horizontal ? event.clientX : event.clientY, zoom, scale:zoom/gridScale, boundary, size:initialSize, active:false, spans:ranges,
        scope:ranges.map(({min,max}) => min === max ? caption(min) : caption(min)+':'+caption(max)).join(', ') };
      showSize(drag);
    });
    return handle;
  };
}
