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

export function wordCellRange(first?: HTMLTableCellElement, last?: HTMLTableCellElement): WordCellRange | undefined {
  if (!first || !last || first === last || first.closest('[data-word-table]') !== last.closest('[data-word-table]')) return;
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
  const table = first?.closest('[data-word-table]');
  if (!first || !last || !table || last.closest('[data-word-table]') !== table) return;
  const row = (cell: HTMLTableCellElement) => (cell.parentElement as HTMLTableRowElement).rowIndex;
  const column = (cell: HTMLTableCellElement) => Number(cell.dataset.wordColumn) || 0;
  const top = Math.min(row(first), row(last));
  const bottom = Math.max(row(first) + first.rowSpan, row(last) + last.rowSpan);
  const left = Math.min(column(first), column(last));
  const right = Math.max(column(first) + first.colSpan, column(last) + last.colSpan);
  for (const cell of cells) {
    if (cell.closest('[data-word-table]') === table && row(cell) < bottom && row(cell) + cell.rowSpan > top
        && column(cell) < right && column(cell) + cell.colSpan > left) {
      cell.dataset.wordCellSelected = '';
    }
  }
}
