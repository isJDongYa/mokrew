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
import type { SourceCommand } from './sheet-workbench.js';
import { isAbortError } from './sheet-inputs.js';
import { sheetColumn, sheetLimits } from '@mokrew/document/sheet-layout';
import type { SheetPageBoundary, SheetPrintPage, sheetAxes } from '@mokrew/document/sheet-layout';
import { element } from '@mokrew/workbench/ui/elements';

type Axes = ReturnType<typeof sheetAxes>;
type PrintBreak = { position: number; min: number; max: number; manual: boolean; pivotCreated: boolean };
export type WorksheetPageBreaks = { rowBreaks?: { breaks: PrintBreak[] }; columnBreaks?: { breaks: PrintBreak[] } };
type PageBoundaryWindow = { fixedRows?: boolean; fixedColumns?: boolean; boundaries: SheetPageBoundary[]; pages: SheetPrintPage[] };
type BoundaryLayer = { node: HTMLElement; boundary: SheetPageBoundary; fixedRows: boolean; fixedColumns: boolean };
type PageLayer = { node: HTMLElement; label: HTMLElement; page: SheetPrintPage; fixedRows: boolean; fixedColumns: boolean };

export function moveWorksheetPageBreak(sheet: string, settings: WorksheetPageBreaks | undefined, kind: 'row' | 'column',
  source: number, destination: number): SourceCommand<'sheet.setPrintSettings'> | undefined {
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
  move?: (boundary: SheetPageBoundary, position: number) => void,
  preview?: (boundary: SheetPageBoundary, position: number, signal: AbortSignal) => Promise<readonly SheetPrintPage[]>) {
  const root = element('div', 'worksheet-page-boundaries');
  const pages: PageLayer[] = groups.flatMap(window=>window.pages.map(page=>{
    const node = element('div','worksheet-print-region');
    const label = element('span','worksheet-page-watermark',language.startsWith('zh') ? '第 '+page.number+' 页' : 'Page '+page.number);
    node.dataset.printPage = String(page.number);
    node.setAttribute('aria-hidden','true');
    node.append(label);
    root.append(node);
    return {node,label,page,fixedRows:window.fixedRows===true,fixedColumns:window.fixedColumns===true};
  }));
  const lines: BoundaryLayer[] = groups.flatMap(window => window.boundaries.map(boundary => {
    const { axis, manual, position } = boundary;
    const row = axis === 'row';
    const line = element('div', 'worksheet-page-boundary');
    line.dataset.axis = axis;
    line.dataset.breakAfter = String(position);
    line.dataset.breakType = manual ? 'manual' : 'automatic';
    const scaleAxis = row ? axes.rows : axes.columns;
    const from = scaleAxis.offset(position + 1);
    if (manual && move) {
      const popover = element('div','worksheet-page-break-popover');
      const readout = element('output','worksheet-page-break-readout');
      const details = element('small','worksheet-page-break-details');
      details.setAttribute('aria-live','polite');
      popover.append(readout,details);
      popover.hidden = details.hidden = true;
      readout.hidden = true;
      line.append(popover);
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
        if (event.key==='Escape' && drag) {
          event.preventDefault();
          event.stopPropagation();
          clear();
          return;
        }
        const next = row ? event.key === 'ArrowDown' : event.key === (rtl ? 'ArrowLeft' : 'ArrowRight');
        const prior = row ? event.key === 'ArrowUp' : event.key === (rtl ? 'ArrowRight' : 'ArrowLeft');
        if (!next && !prior) return;
        event.preventDefault();
        event.stopPropagation();
        move(boundary, position + (next ? 1 : -1));
      });
      let drag: { pointer: number; start: number; scale: number; position: number } | undefined;
      let pending: AbortController | undefined;
      let timer: ReturnType<typeof setTimeout> | undefined;
      function showPages(next: number): void {
        if (!preview) return;
        pending?.abort();
        clearTimeout(timer);
        details.hidden = true;
        const controller = new AbortController();
        pending = controller;
        timer = setTimeout(()=>{
          if (!line.isConnected) return;
          void preview(boundary,next,controller.signal).then(pages=>{
            if (controller.signal.aborted || drag?.position!==next || !line.isConnected || !pages.length) return;
            const visible = pages.slice(0,4).map(page=>{
              const address = sheetColumn(page.left)+page.top+':'+sheetColumn(page.right)+page.bottom;
              return (language.startsWith('zh') ? '第 '+page.number+' 页 ' : 'Page '+page.number+' ')+address;
            });
            details.textContent = visible.join(' · ')+(pages.length>visible.length ? ' …' : '');
            details.hidden = false;
          }).catch((error:unknown)=>{ if (!controller.signal.aborted && !isAbortError(error)) console.warn('Worksheet page preview failed',error) });
        },60);
      }
      const point = (event: PointerEvent) => row ? event.clientY : event.clientX;
      const paint = (event: PointerEvent) => {
        if (!drag) return;
        const pixel = from + (point(event) - drag.start) * (rtl && !row ? -1 : 1) / drag.scale;
        const index = scaleAxis.at(Math.min(scaleAxis.total - 1, Math.max(0, pixel)));
        const near = Math.abs(pixel - scaleAxis.offset(index)) <= Math.abs(pixel - scaleAxis.offset(index + 1)) ? index : index + 1;
        const exact = Math.max(2, Math.min(row ? sheetLimits.rows : sheetLimits.columns, near));
        const next = exact-1;
        if (readout.hidden || next!==drag.position) showPages(next);
        drag.position = next;
        const delta = (scaleAxis.offset(exact) - from) * (rtl && !row ? -1 : 1);
        line.style.transform = row ? `translateY(${delta}px)` : `translateX(${delta}px)`;
        const target = row ? drag.position : sheetColumn(drag.position);
        readout.value = language.startsWith('zh') ? (row ? '分页在第 '+target+' 行后' : '分页在 '+target+' 列后')
          : (row ? 'Page break after row ' : 'Page break after column ')+target;
        popover.hidden = readout.hidden = false;
      };
      const clear = () => {
        const pointer = drag?.pointer;
        drag = undefined;
        line.style.transform = '';
        delete line.dataset.dragging;
        readout.hidden = popover.hidden = true;
        pending?.abort();
        clearTimeout(timer);
        if (pointer!==undefined && line.hasPointerCapture(pointer)) line.releasePointerCapture(pointer);
      };
      line.addEventListener('pointerdown', event => {
        if (event.button !== 0 || drag) return;
        const size = line.getBoundingClientRect();
        const thickness = row ? line.offsetHeight : line.offsetWidth;
        if (!thickness) return;
        event.preventDefault();
        event.stopPropagation();
        line.focus({preventScroll:true});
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
      line.addEventListener('pointercancel', clear);
    }
    root.append(line);
    return { node: line, boundary, fixedRows: window.fixedRows === true, fixedColumns: window.fixedColumns === true };
  }));
  return {root,lines,pages};
}

export function positionWorksheetPageBoundaries(layer: ReturnType<typeof mountWorksheetPageBoundaries>, axes: Axes,
  origin: { width: number; height: number }, x: number, y: number,
  frozen: { row: number; column: number }) {
  const fixedX = axes.columns.offset(frozen.column+1), fixedY = axes.rows.offset(frozen.row+1);
  for (const {node,label,page,fixedRows,fixedColumns} of layer.pages) {
    const left = axes.columns.offset(page.left), right = axes.columns.offset(page.right+1);
    const top = axes.rows.offset(page.top), bottom = axes.rows.offset(page.bottom+1);
    const clipLeft = fixedColumns ? left : Math.max(left,x+fixedX);
    const clipRight = fixedColumns ? Math.min(right,fixedX) : right;
    const clipTop = fixedRows ? top : Math.max(top,y+fixedY);
    const clipBottom = fixedRows ? Math.min(bottom,fixedY) : bottom;
    node.hidden = clipRight<=clipLeft || clipBottom<=clipTop;
    if (node.hidden) continue;
    node.style.insetInlineStart = origin.width+clipLeft+(fixedColumns?x:0)+'px';
    node.style.top = origin.height+clipTop+(fixedRows?y:0)+'px';
    node.style.width = clipRight-clipLeft+'px';
    node.style.height = clipBottom-clipTop+'px';
    node.style.borderInlineStartWidth = clipLeft===left ? '1px' : '0';
    node.style.borderInlineEndWidth = clipRight===right ? '1px' : '0';
    node.style.borderBlockStartWidth = clipTop===top ? '1px' : '0';
    node.style.borderBlockEndWidth = clipBottom===bottom ? '1px' : '0';
    const centerX = (left+right)/2, centerY = (top+bottom)/2;
    label.hidden = right-left<80 || bottom-top<40 || centerX<clipLeft || centerX>=clipRight || centerY<clipTop || centerY>=clipBottom;
    if (!label.hidden) {
      label.style.insetInlineStart = centerX-clipLeft+'px';
      label.style.top = centerY-clipTop+'px';
    }
  }
  for (const { node, boundary, fixedRows, fixedColumns } of layer.lines) {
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
