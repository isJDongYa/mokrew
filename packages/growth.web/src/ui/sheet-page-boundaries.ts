import { sheetLimits } from '@mokrew/document/sheet-layout';
import type { SheetPageBoundary, sheetAxes } from '@mokrew/document/sheet-layout';
import { element } from './dom.js';

type Axes = ReturnType<typeof sheetAxes>;
type PrintBreak = { position: number; min: number; max: number; manual: boolean; pivotCreated: boolean };
export type WorksheetPageBreaks = { rowBreaks?: { breaks: PrintBreak[] }; columnBreaks?: { breaks: PrintBreak[] } };
type PageBoundaryWindow = { fixedRows?: boolean; fixedColumns?: boolean; boundaries: SheetPageBoundary[] };
type BoundaryLayer = { node: HTMLElement; boundary: SheetPageBoundary; fixedRows: boolean; fixedColumns: boolean };

export function moveWorksheetPageBreak(sheet: string, settings: WorksheetPageBreaks | undefined, kind: 'row' | 'column',
  source: number, destination: number): Record<string, unknown> | undefined {
  const key = kind === 'row' ? 'rowBreaks' : 'columnBreaks';
  const breaks = settings?.[key]?.breaks ?? [];
  const maximum = (kind === 'row' ? sheetLimits.rows : sheetLimits.columns) - 1;
  const moved = breaks.find(entry => entry.position === source && entry.manual);
  if (destination < 1 || destination > maximum || !moved || breaks.some(entry => entry.position === destination)) return undefined;
  return { kind: 'sheet.setPrintSettings', sheetId: sheet,
    [key]: breaks.map(entry => ({ id: entry === moved ? destination : entry.position,
      min: entry.min, max: entry.max, manual: entry.manual, pivotCreated: entry.pivotCreated })),
  };
}

export function mountWorksheetPageBoundaries(groups: PageBoundaryWindow[], axes: Axes, rtl: boolean, language: string,
  move?: (boundary: SheetPageBoundary, position: number) => void): { root: HTMLElement; lines: BoundaryLayer[] } {
  const root = element('div', 'worksheet-page-boundaries');
  const lines = groups.flatMap(window => window.boundaries.map(boundary => {
    const { axis, manual, position } = boundary;
    const row = axis === 'row';
    const line = element('div', 'worksheet-page-boundary');
    line.dataset.axis = axis;
    line.dataset.breakAfter = String(position);
    line.dataset.breakType = manual ? 'manual' : 'automatic';
    const scaleAxis = row ? axes.rows : axes.columns;
    const from = scaleAxis.offset(position + 1);
    if (manual && move) {
      line.tabIndex = 0;
      line.setAttribute('role', 'separator');
      line.setAttribute('aria-orientation', row ? 'horizontal' : 'vertical');
      line.setAttribute('aria-label', language.startsWith('zh') ?
        (row ? '移动行分页符' : '移动列分页符') : (row ? 'Move row page break' : 'Move column page break'));
      line.setAttribute('aria-valuenow', String(position));
      line.setAttribute('aria-valuemin', '1');
      line.setAttribute('aria-valuemax', String((row ? sheetLimits.rows : sheetLimits.columns) - 1));
      line.dataset.draggable = '';
      line.addEventListener('keydown', event => {
        const next = row ? event.key === 'ArrowDown' : event.key === (rtl ? 'ArrowLeft' : 'ArrowRight');
        const prior = row ? event.key === 'ArrowUp' : event.key === (rtl ? 'ArrowRight' : 'ArrowLeft');
        if (!next && !prior) return;
        event.preventDefault();
        event.stopPropagation();
        move(boundary, position + (next ? 1 : -1));
      });
      let drag: { pointer: number; start: number; scale: number; position: number } | undefined;
      const point = (event: PointerEvent) => row ? event.clientY : event.clientX;
      const paint = (event: PointerEvent) => {
        if (!drag) return;
        const pixel = from + (point(event) - drag.start) * (rtl && !row ? -1 : 1) / drag.scale;
        const index = scaleAxis.at(Math.min(scaleAxis.total - 1, Math.max(0, pixel)));
        const near = Math.abs(pixel - scaleAxis.offset(index)) <= Math.abs(pixel - scaleAxis.offset(index + 1)) ? index : index + 1;
        const exact = Math.max(2, Math.min(row ? sheetLimits.rows : sheetLimits.columns, near));
        drag.position = exact - 1;
        const delta = (scaleAxis.offset(exact) - from) * (rtl && !row ? -1 : 1);
        line.style.transform = row ? `translateY(${delta}px)` : `translateX(${delta}px)`;
      };
      const clear = () => { drag = undefined; line.style.transform = ''; delete line.dataset.dragging };
      line.addEventListener('pointerdown', event => {
        if (event.button !== 0 || drag) return;
        const size = line.getBoundingClientRect();
        const thickness = row ? line.offsetHeight : line.offsetWidth;
        if (!thickness) return;
        event.preventDefault();
        event.stopPropagation();
        drag = { pointer: event.pointerId, start: point(event), scale: (row ? size.height : size.width) / thickness, position };
        line.dataset.dragging = '';
        line.setPointerCapture(event.pointerId);
      });
      line.addEventListener('pointermove', event => {
        if (drag?.pointer === event.pointerId) paint(event);
      });
      line.addEventListener('pointerup', event => {
        if (drag?.pointer !== event.pointerId) return;
        paint(event);
        const next = drag.position;
        clear();
        if (next !== position) move(boundary, next);
      });
      line.addEventListener('lostpointercapture', clear);
    }
    root.append(line);
    return { node: line, boundary, fixedRows: window.fixedRows === true, fixedColumns: window.fixedColumns === true };
  }));
  return { root, lines };
}

export function positionWorksheetPageBoundaries(lines: BoundaryLayer[], axes: Axes, origin: { width: number; height: number }, x: number, y: number,
  frozen: { row: number; column: number }) {
  for (const { node, boundary, fixedRows, fixedColumns } of lines) {
    const { axis, position, start, stop } = boundary;
    const row = axis === 'row';
    const left = axes.columns.offset(row ? start : position + 1);
    const top = axes.rows.offset(row ? position + 1 : start);
    const width = row ? axes.columns.offset(stop + 1) - left : 6;
    const height = row ? 6 : axes.rows.offset(stop + 1) - top;
    const shiftX = fixedColumns ? x : 0;
    const shiftY = fixedRows ? y : 0;
    const visibleLeft = fixedColumns ? left : Math.max(left, x + axes.columns.offset(frozen.column + 1));
    const visibleTop = fixedRows ? top : Math.max(top, y + axes.rows.offset(frozen.row + 1));
    node.hidden = row ? top < visibleTop || left + width <= visibleLeft : left < visibleLeft || top + height <= visibleTop;
    node.style.insetInlineStart = (origin.width + visibleLeft + shiftX - (row ? 0 : 3)) + 'px';
    node.style.top = (origin.height + visibleTop + shiftY - (row ? 3 : 0)) + 'px';
    node.style.width = (width - visibleLeft + left) + 'px';
    node.style.height = (height - visibleTop + top) + 'px';
  }
}
