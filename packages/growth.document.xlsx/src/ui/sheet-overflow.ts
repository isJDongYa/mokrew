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
import type { SheetMerge, sheetAxes } from '@mokrew/document/sheet-layout';
import { sheetTextCanOverflow } from '@mokrew/xlsx-shared/text-layout';
import { element } from '@mokrew/workbench/ui/elements';
import { layoutSheetCell, paintSheetText, sheetTextLeft } from './sheet-cell.js';
import type { Cell } from './sheet-cell.js';

type Axes = ReturnType<typeof sheetAxes>;
type Point = { row: number; column: number };
type Pane = { element: HTMLElement; top: number; left: number; bottom: number; right: number; fixedRows: boolean; fixedColumns: boolean;
  pieces:{element:HTMLElement;left:number;top:number}[] };

export function createSheetOverflow(document: Document, cells: Iterable<Cell, void, void>, merges: readonly SheetMerge[],
  axes: Axes, freeze: Point, rtl: boolean) {
  const splitX = axes.columns.offset(freeze.column + 1);
  const splitY = axes.rows.offset(freeze.row + 1);
  const panes: Pane[] = [];
  for (const fixedRows of freeze.row ? [false, true] : [false]) for (const fixedColumns of freeze.column ? [false, true] : [false]) {
    const node = element('div', 'worksheet-overflow-pane');
    node.setAttribute('aria-hidden', 'true');
    if (fixedRows) node.dataset.fixedRows = '';
    if (fixedColumns) node.dataset.fixedColumns = '';
    const pane = { element: node, left: fixedColumns ? 0 : splitX, right: fixedColumns ? splitX : axes.columns.total,
      top: fixedRows ? 0 : splitY, bottom: fixedRows ? splitY : axes.rows.total, fixedRows, fixedColumns,pieces:[] };
    panes.push(pane);
  }
  const across=new Map<number,Set<number>>();
  const rows = new Map<number, Cell[]>();
  for (const cell of cells) {
    if(!cell.occupied&&cell.style?.horizontalMode==='centerContinuous'){
      const list=across.get(cell.row)??new Set<number>();list.add(cell.column);across.set(cell.row,list);
    }
    if (!cell.occupied || !axes.columns.size(cell.column) || !axes.rows.size(cell.row)) continue;
    const row = rows.get(cell.row) ?? [];
    row.push(cell);
    rows.set(cell.row, row);
  }
  for (const [index, row] of rows) {
    row.sort((left, right) => left.column - right.column);
    const inRow = merges.filter(merge => merge.startRow <= index && merge.endRow >= index);
    for (const [position, cell] of row.entries()) {
      const centered=cell.style?.horizontalMode==='centerContinuous';
      if (cell.style?.horizontalMode==='fill'||(!centered&&!sheetTextCanOverflow(cell)) || inRow.some(merge => merge.startColumn <= cell.column && merge.endColumn >= cell.column)) continue;
      const x = axes.columns.offset(cell.column);
      const y = axes.rows.offset(index);
      const sourceWidth=axes.columns.size(cell.column);
      let last=cell.column;
      if(centered)while(across.get(index)?.has(last+1)&&!inRow.some(m=>m.startColumn===last+1))last++;
      const width=axes.columns.offset(last+1)-x;
      const height = axes.rows.size(index);
      const layout = layoutSheetCell(document, cell, width);
      const leftInCell = sheetTextLeft(cell, layout, width);
      const pen = x + (rtl ? width - leftInCell - layout.boxWidth : leftInCell);
      if (pen >= x && pen + layout.boxWidth <= x + sourceWidth) continue;
      let leftLimit = axes.columns.offset((row[position - 1]?.column ?? 0) + 1);
      let rightLimit = row[position + 1] ? axes.columns.offset(itemAt(row, position + 1).column) : axes.columns.total;
      for (const merge of inRow) {
        if (merge.endColumn < cell.column) leftLimit = Math.max(leftLimit, axes.columns.offset(merge.endColumn + 1));
        if (merge.startColumn > cell.column) rightLimit = Math.min(rightLimit, axes.columns.offset(merge.startColumn));
      }
      const start = Math.max(pen, leftLimit);
      const end = Math.min(pen + layout.boxWidth, rightLimit);
      for (const pane of panes) {
        if (y < pane.top || y >= pane.bottom) continue;
        add(Math.max(pane.left, start), Math.min(x, pane.right, end), pane);
        add(Math.max(x + sourceWidth, pane.left, start), Math.min(pane.right, end), pane);
      }
      function add(left: number, right: number, pane: Pane) {
        if (right <= left) return;
        const piece = element('div', 'worksheet-overflow-text');
        piece.dataset.sourceCell = cell.ref;
        piece.style.width = right - left + 'px';
        piece.style.height = height + 'px';
        paintSheetText(piece, cell, { width, height }, layout, rtl ? right - x - width : x - left);
        pane.element.append(piece);
        pane.pieces.push({element:piece,left,top:y});
      }
    }
  }
  return panes;
}

export function positionSheetOverflow(panes: ReturnType<typeof createSheetOverflow>, x: number, y: number,
  scrollOffset: number, scrollTop: number, shift: { x:number; y:number }, viewport: {width:number;height:number}) {
  for (const pane of panes) {
    const left = pane.left+(pane.fixedColumns?0:scrollOffset);
    const top = pane.top+(pane.fixedRows?0:scrollTop);
    const right = Math.min(pane.right,viewport.width-x+(pane.fixedColumns?0:scrollOffset));
    const bottom = Math.min(pane.bottom,viewport.height-y+(pane.fixedRows?0:scrollTop));
    pane.element.style.insetInlineStart = x+left+shift.x+(pane.fixedColumns?scrollOffset:0)+'px';
    pane.element.style.top = y+top+shift.y+(pane.fixedRows?scrollTop:0)+'px';
    pane.element.style.width = Math.max(0,right-left)+'px';
    pane.element.style.height = Math.max(0,bottom-top)+'px';
    for (const piece of pane.pieces) {
      piece.element.style.insetInlineStart = piece.left-left+'px';
      piece.element.style.top = piece.top-top+'px';
    }
  }
}
