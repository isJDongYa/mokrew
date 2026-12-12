export type WordCellRange = { startCellId: string; endCellId: string };
export type WordTableMetrics = { rows: { rowId: string; height: number }[]; columns: number[] };

export function wordTablePointFactor(table: HTMLTableElement): number {
  const page = table.closest<HTMLElement>('.office-page');
  const scale = page?.offsetWidth ? page.getBoundingClientRect().width / page.offsetWidth : 1;
  return .75 / (scale || 1);
}

export function wordTableMetrics(table: HTMLTableElement | null): WordTableMetrics | undefined {
  if (!table) return;
  const pointFactor = wordTablePointFactor(table);
  return {
    rows: [...table.rows].flatMap(row => row.dataset.wordRow && !row.hasAttribute('data-word-row-fragment')
      ? [{ rowId: row.dataset.wordRow, height: row.getBoundingClientRect().height * pointFactor }] : []),
    columns: [...table.querySelectorAll('colgroup > col')].filter(col => col.closest('table') === table)
      .map(col => col.getBoundingClientRect().width * pointFactor),
  };
}

export function wordCell(node?: Element | null): HTMLTableCellElement | undefined {
  return node?.closest<HTMLTableCellElement>('[data-word-cell]') ?? undefined;
}

export function wordCellParagraph(cell: HTMLTableCellElement): HTMLElement | undefined {
  return [...cell.querySelectorAll<HTMLElement>('p[data-paragraph]')].find(paragraph => wordCell(paragraph) === cell);
}

export function wordTableCells(root: HTMLElement, tableId: string): HTMLTableCellElement[] {
  const cells = new Map<string, HTMLTableCellElement>();
  for (const cell of root.querySelectorAll<HTMLTableCellElement>('[data-word-cell]')) {
    const id = cell.dataset.wordCell!;
    if (!cells.has(id) && !cell.closest('[data-word-repeated-header]')
      && cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable === tableId) cells.set(id, cell);
  }
  return [...cells.values()];
}

export function wordAdjacentTableCell(cells: HTMLTableCellElement[], rowIds: readonly string[], active: HTMLTableCellElement,
  key: 'ArrowLeft' | 'ArrowRight' | 'ArrowUp' | 'ArrowDown'): HTMLTableCellElement | undefined {
  const rowId = (cell: HTMLTableCellElement) => cell.closest<HTMLElement>('[data-word-row]')?.dataset.wordRow ?? '';
  const row = rowId(active);
  if (key === 'ArrowLeft' || key === 'ArrowRight') {
    const neighbors = cells.filter(cell => rowId(cell) === row);
    const rtl = getComputedStyle(active).direction === 'rtl';
    return neighbors[neighbors.indexOf(active) + ((key === 'ArrowRight') !== rtl ? 1 : -1)];
  }
  const start = rowIds.indexOf(row);
  if (start < 0) return;
  const column = Number(active.dataset.wordColumn) || 0;
  const direction = key === 'ArrowDown' ? 1 : -1;
  const overlapping = cells.filter(cell => {
    const left = Number(cell.dataset.wordColumn) || 0;
    return cell !== active && left <= column && left + cell.colSpan > column;
  }).map(cell => ({ cell, row: rowIds.indexOf(rowId(cell)) })).filter(item => item.row >= 0);
  for (let index = start + direction; index >= 0 && index < rowIds.length; index += direction) {
    const candidate = overlapping.find(({ cell, row }) => row <= index && row + cell.rowSpan > index);
    if (candidate) return candidate.cell;
  }
}

export function wordCellRange(first?: HTMLTableCellElement, last?: HTMLTableCellElement, includeSingle = false): WordCellRange | undefined {
  const tableId = first?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
  if (!first || !last || !includeSingle && first === last || !tableId || tableId !== last.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable) return;
  const startCellId = first.dataset.wordCell;
  const endCellId = last.dataset.wordCell;
  if (startCellId && endCellId) return { startCellId, endCellId };
}

export function paintWordCellRange(root: HTMLElement, range?: WordCellRange): void {
  for (const cell of root.querySelectorAll('[data-word-cell-selected]')) cell.removeAttribute('data-word-cell-selected');
  if (!range) return;
  const cells = [...root.querySelectorAll<HTMLTableCellElement>('[data-word-cell]')];
  const first = cells.find(cell => cell.dataset.wordCell === range.startCellId);
  const last = cells.find(cell => cell.dataset.wordCell === range.endCellId);
  const id = first?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
  if (!first || !last || !id || last.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable !== id) return;
  const tableCells = cells.filter(cell => cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable === id);
  const rows = new Map<string, number>();
  for (const cell of tableCells) {
    const id = cell.closest<HTMLElement>('[data-word-row]')?.dataset.wordRow;
    if (id && !rows.has(id)) rows.set(id, rows.size);
  }
  const row = (cell: HTMLTableCellElement) => rows.get(cell.closest<HTMLElement>('[data-word-row]')?.dataset.wordRow ?? '') ?? 0;
  const column = (cell: HTMLTableCellElement) => Number(cell.dataset.wordColumn) || 0;
  let top = Math.min(row(first), row(last)), bottom = Math.max(row(first) + first.rowSpan, row(last) + last.rowSpan);
  let left = Math.min(column(first), column(last)), right = Math.max(column(first) + first.colSpan, column(last) + last.colSpan);
  const intersects = (cell: HTMLTableCellElement) => row(cell) < bottom && row(cell) + cell.rowSpan > top
    && column(cell) < right && column(cell) + cell.colSpan > left;
  let expanded: boolean;
  do {
    expanded = false;
    for (const cell of tableCells) {
      if (!intersects(cell)) continue;
      const y = row(cell), x = column(cell);
      if (y >= top && y + cell.rowSpan <= bottom && x >= left && x + cell.colSpan <= right) continue;
      top = Math.min(top, y);
      bottom = Math.max(bottom, y + cell.rowSpan);
      left = Math.min(left, x);
      right = Math.max(right, x + cell.colSpan);
      expanded = true;
    }
  } while (expanded);
  for (const cell of tableCells) if (intersects(cell)) cell.dataset.wordCellSelected = '';
}
