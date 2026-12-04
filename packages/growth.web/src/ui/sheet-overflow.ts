import type { SheetMerge, sheetAxes } from '@mokrew/document/sheet-layout';
import { sheetTextCanOverflow } from '@mokrew/document/xlsx/text-layout';
import { element } from './dom.js';
import { layoutSheetCell, paintSheetText, sheetTextLeft } from './sheet-cell.js';
import type { Cell } from './sheet-cell.js';

type Axes = ReturnType<typeof sheetAxes>;
type Point = { row: number; column: number };
type Pane = { element: HTMLElement; top: number; left: number; bottom: number; right: number; fixedRows: boolean; fixedColumns: boolean };

export function createSheetOverflow(document: Document, cells: Iterable<Cell>, merges: readonly SheetMerge[],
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
      top: fixedRows ? 0 : splitY, bottom: fixedRows ? splitY : axes.rows.total, fixedRows, fixedColumns };
    node.style.width = pane.right - pane.left + 'px';
    node.style.height = pane.bottom - pane.top + 'px';
    panes.push(pane);
  }
  const rows = new Map<number, Cell[]>();
  for (const cell of cells) {
    if (!cell.occupied || !axes.columns.size(cell.column) || !axes.rows.size(cell.row)) continue;
    const row = rows.get(cell.row) ?? [];
    row.push(cell);
    rows.set(cell.row, row);
  }
  for (const [index, row] of rows) {
    row.sort((left, right) => left.column - right.column);
    const inRow = merges.filter(merge => merge.startRow <= index && merge.endRow >= index);
    for (const [position, cell] of row.entries()) {
      if (!sheetTextCanOverflow(cell) || inRow.some(merge => merge.startColumn <= cell.column && merge.endColumn >= cell.column)) continue;
      const x = axes.columns.offset(cell.column);
      const y = axes.rows.offset(index);
      const width = axes.columns.size(cell.column);
      const height = axes.rows.size(index);
      const layout = layoutSheetCell(document, cell, width);
      const leftInCell = sheetTextLeft(cell, layout, width);
      const pen = x + (rtl ? width - leftInCell - layout.boxWidth : leftInCell);
      if (pen >= x && pen + layout.boxWidth <= x + width) continue;
      let leftLimit = axes.columns.offset((row[position - 1]?.column ?? 0) + 1);
      let rightLimit = row[position + 1] ? axes.columns.offset(row[position + 1]!.column) : axes.columns.total;
      for (const merge of inRow) {
        if (merge.endColumn < cell.column) leftLimit = Math.max(leftLimit, axes.columns.offset(merge.endColumn + 1));
        if (merge.startColumn > cell.column) rightLimit = Math.min(rightLimit, axes.columns.offset(merge.startColumn));
      }
      const start = Math.max(pen, leftLimit);
      const end = Math.min(pen + layout.boxWidth, rightLimit);
      for (const pane of panes) {
        if (y < pane.top || y >= pane.bottom) continue;
        add(Math.max(pane.left, start), Math.min(x, pane.right, end), pane);
        add(Math.max(x + width, pane.left, start), Math.min(pane.right, end), pane);
      }
      function add(left: number, right: number, pane: Pane) {
        if (right <= left) return;
        const piece = element('div', 'worksheet-overflow-text');
        piece.dataset.sourceCell = cell.ref;
        piece.style.insetInlineStart = left - pane.left + 'px';
        piece.style.top = y - pane.top + 'px';
        piece.style.width = right - left + 'px';
        piece.style.height = height + 'px';
        paintSheetText(piece, cell, { width, height }, layout, rtl ? right - x - width : x - left);
        pane.element.append(piece);
      }
    }
  }
  return panes;
}

export function positionSheetOverflow(panes: ReturnType<typeof createSheetOverflow>, x: number, y: number,
  scrollOffset: number, scrollTop: number, rtl: boolean) {
  for (const pane of panes) {
    pane.element.style.insetInlineStart = x + pane.left + (pane.fixedColumns ? scrollOffset : 0) + 'px';
    pane.element.style.top = y + pane.top + (pane.fixedRows ? scrollTop : 0) + 'px';
    const clip = pane.fixedColumns ? 0 : scrollOffset;
    pane.element.style.clipPath = `inset(${pane.fixedRows ? 0 : scrollTop}px ${rtl ? clip : 0}px 0 ${rtl ? 0 : clip}px)`;
  }
}
