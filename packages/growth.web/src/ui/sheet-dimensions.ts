import { sheetColumnPixels, sheetColumnWidth, sheetRowPixels, sheetRowPoints } from '@mokrew/document/sheet-layout';
import { element } from './dom.js';
import type { Fields } from './office-ribbon.js';

export type SheetAxis = 'row' | 'column';
export type SheetAxisCommand = (command: Fields) => Promise<void>;

export function sheetAxisFit(sheetId: string, axis: SheetAxis, min: number, max: number): Fields {
  return { kind: axis === 'column' ? 'sheet.autoFitColumns' : 'sheet.autoFitRows', sheetId, min, max };
}

export function sheetAxisVisibility(sheetId: string, axis: SheetAxis, min: number, max: number, hidden: boolean): Fields {
  if (axis === 'column') return { kind: 'sheet.setColumnProperties', sheetId, min, max, hidden };
  if (min === max) return { kind: 'sheet.setRowProperties', sheetId, row: min, hidden };
  if (max - min + 1 > 1_000) throw new RangeError('一次最多调整 1000 行 / Select up to 1000 rows at a time');
  return { kind: 'document.batch', commands: Array.from({ length: max - min + 1 }, (_, index) => ({
    kind: 'sheet.setRowProperties', sheetId, row: min + index, hidden,
  })) };
}

export type SheetAxisSpan = { min: number; max: number };

export function sheetAxisSizes(sheetId: string, axis: SheetAxis, spans: readonly SheetAxisSpan[], size: number): Fields {
  const count = spans.reduce((total, span) => total + span.max - span.min + 1, 0);
  if (axis === 'row' && count > 1_000) throw new RangeError('一次最多调整 1000 行 / Select up to 1000 rows at a time');
  const commands = spans.flatMap<Fields>(({min,max}) => axis === 'column'
    ? [{ kind: 'sheet.setColumnProperties', sheetId, min, max, width: size, bestFit: false }]
    : Array.from({ length:max-min+1 }, (_, offset) => ({ kind:'sheet.setRowProperties', sheetId, row:min+offset, height:size })));
  return commands.length === 1 ? commands[0]! : { kind:'document.batch', commands };
}

export function sheetDimensionDrag(grid: HTMLElement, signal: AbortSignal, commit: (command: () => Fields) => void) {
  const guide = element('div', 'worksheet-resize-guide');
  guide.hidden = true;
  guide.setAttribute('aria-hidden', 'true');
  grid.append(guide);

  type Resize = { sheetId: string; axis: SheetAxis; index: number; initialSize: number; digitWidth: number;
    pointer: number; point: number; zoom: number; boundary: number; direction: number; size: number; fit: () => void; spans: readonly SheetAxisSpan[] };
  let drag: Resize | undefined;
  let previousClick: { axis: SheetAxis; index: number; sheetId: string; time: number } | undefined;
  function update(event: PointerEvent): void {
    if (!drag || event.pointerId !== drag.pointer) return;
    const { axis, digitWidth, initialSize, point, zoom, boundary, direction } = drag;
    const maximum = axis === 'column' ? sheetColumnPixels(255, digitWidth) : sheetRowPixels(409.5);
    const position = axis === 'column' ? event.clientX : event.clientY;
    drag.size = Math.max(1, Math.min(maximum, initialSize + Math.round(direction * (position - point) / zoom)));
    guide.style[axis === 'column' ? 'left' : 'top'] = boundary + direction * (drag.size - initialSize) + 'px';
  }
  function clear(): Resize | undefined {
    const previous = drag;
    drag = undefined;
    guide.hidden = true;
    if (previous && grid.hasPointerCapture(previous.pointer)) grid.releasePointerCapture(previous.pointer);
    return previous;
  }
  grid.addEventListener('pointermove', update, { signal });
  grid.addEventListener('pointerup', event => {
    if (event.pointerId !== drag?.pointer) return;
    update(event);
    const finished = clear();
    if (!finished) return;
    const { sheetId, axis, index, size, digitWidth } = finished;
    if (finished.size === finished.initialSize) {
      if (previousClick?.axis === axis && previousClick.index === index && previousClick.sheetId === sheetId
          && event.timeStamp - previousClick.time < 500) {
        previousClick = undefined;
        finished.fit();
      } else previousClick = { axis, index, sheetId, time: event.timeStamp };
      return;
    }
    previousClick = undefined;
    commit(() => sheetAxisSizes(sheetId, axis, finished.spans,
      axis === 'column' ? sheetColumnWidth(size, digitWidth) : sheetRowPoints(size)));
  }, { signal });
  const cancel = (event: PointerEvent) => { if (event.pointerId === drag?.pointer) clear() };
  grid.addEventListener('pointercancel', cancel, { signal });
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
    initialSize: number, digitWidth: number, fit: () => void, spans: () => readonly SheetAxisSpan[]): HTMLElement {
    const handle = element('span', 'worksheet-heading-resize');
    handle.setAttribute('role', 'separator');
    handle.setAttribute('aria-orientation', axis === 'column' ? 'vertical' : 'horizontal');
    handle.setAttribute('aria-label', label);
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0 || drag) return;
      event.preventDefault();
      event.stopPropagation();
      const zoom = header.getBoundingClientRect()[axis === 'column' ? 'width' : 'height'] / Math.max(1, initialSize) || 1;
      const horizontal = axis === 'column';
      const direction = horizontal && grid.dir === 'rtl' ? -1 : 1;
      const box = header.getBoundingClientRect();
      const origin = grid.getBoundingClientRect();
      const boundary = (horizontal ? (direction < 0 ? box.left : box.right) - origin.left : box.bottom - origin.top) / zoom;
      drag = { sheetId, axis, index, initialSize, digitWidth, fit, pointer: event.pointerId, direction,
        point: horizontal ? event.clientX : event.clientY, zoom, boundary, size: initialSize, spans: spans() };
      guide.dataset.axis = axis;
      guide.hidden = false;
      update(event);
      grid.setPointerCapture(event.pointerId);
    });
    return handle;
  };
}
