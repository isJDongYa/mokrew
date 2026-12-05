import { element } from './dom.js';
import { wordTableMetrics, wordTablePointFactor } from './word-table-selection.js';

type ColumnResize = { kind: 'word.resizeTableColumn'; tableId: string; column: number; delta: number; measuredColumns: number[] };

function columnEdge(event: PointerEvent) {
  const cell = event.target instanceof Element ? event.target.closest<HTMLTableCellElement>('td[data-word-column],th[data-word-column]') : null;
  const table = cell?.closest<HTMLTableElement>('table[data-word-table]');
  if (!cell || !table?.dataset.wordTable || event.target instanceof Element && event.target.closest('button,input,select')) return;
  const box = cell.getBoundingClientRect();
  const fromLeft = Math.abs(event.clientX - box.left);
  const fromRight = Math.abs(event.clientX - box.right);
  if (Math.min(fromLeft, fromRight) > 5) return;
  const right = fromRight <= fromLeft;
  const direction = getComputedStyle(table).direction === 'rtl' ? -1 : 1;
  const afterCell = right === (direction === 1);
  const column = Number(cell.dataset.wordColumn) + (afterCell ? cell.colSpan - 1 : -1);
  if (column < 0) return;
  return { table, tableId: table.dataset.wordTable, column, x: right ? box.right : box.left, direction };
}

export function wordColumnResize(root: HTMLElement, resize: (command: ColumnResize) => void, signal: AbortSignal): void {
  const guide = element('div', 'word-column-guide');
  guide.setAttribute('aria-hidden', 'true');
  let drag: (NonNullable<ReturnType<typeof columnEdge>> & {
    pointer: number; start: number; tableLeft: number; pointFactor: number; measuredColumns: number[]; min: number; max: number; delta: number;
  }) | undefined;

  function finish(): void {
    const pointer = drag?.pointer;
    drag = undefined;
    delete root.dataset.wordColumnEdge;
    guide.remove();
    if (pointer !== undefined && root.hasPointerCapture(pointer)) root.releasePointerCapture(pointer);
  }

  const updateGuide = () => {
    if (!drag) return;
    const visible = root.getBoundingClientRect();
    const bounds = drag.table.getBoundingClientRect();
    const top = Math.max(visible.top, bounds.top);
    Object.assign(guide.style, {
      left: drag.x + bounds.left - drag.tableLeft + drag.delta * drag.direction / drag.pointFactor + 'px',
      top: top + 'px',
      height: Math.max(0, Math.min(bounds.bottom, visible.bottom) - top) + 'px',
    });
  };

  root.addEventListener('pointermove', event => {
    if (drag?.pointer === event.pointerId) {
      event.preventDefault();
      event.stopPropagation();
      const change = (event.clientX - drag.start) * drag.direction * drag.pointFactor;
      drag.delta = Math.min(drag.max, Math.max(drag.min, change));
      updateGuide();
    } else {
      root.toggleAttribute('data-word-column-edge', !event.buttons && event.pointerType !== 'touch' && Boolean(columnEdge(event)));
    }
  }, { signal, capture: true });
  root.addEventListener('pointerleave', () => { if (!drag) delete root.dataset.wordColumnEdge }, { signal });
  root.addEventListener('pointerdown', event => {
    if (drag || event.button !== 0 || event.pointerType === 'touch') return;
    const edge = columnEdge(event);
    if (!edge) return;
    const measuredColumns = wordTableMetrics(edge.table)?.columns;
    if (!measuredColumns?.[edge.column] || !measuredColumns.every(width => width > 0)) return;
    const pointFactor = wordTablePointFactor(edge.table);
    const width = measuredColumns[edge.column]!;
    const next = measuredColumns[edge.column + 1];
    const container = edge.table.parentElement?.getBoundingClientRect();
    const room = container ? (edge.direction === 1 ? container.right - edge.x : edge.x - container.left) * pointFactor : 0;
    drag = { ...edge, pointer: event.pointerId, start: event.clientX, tableLeft: edge.table.getBoundingClientRect().left, pointFactor, measuredColumns, delta: 0,
      min: Math.min(12, width) - width, max: next === undefined ? Math.max(0, room) : next - Math.min(12, next) };
    event.preventDefault();
    event.stopImmediatePropagation();
    root.dataset.wordColumnEdge = '';
    root.setPointerCapture(event.pointerId);
    root.append(guide);
    updateGuide();
  }, { signal, capture: true });
  root.addEventListener('pointerup', event => {
    if (drag?.pointer !== event.pointerId) return;
    const { tableId, column, delta, measuredColumns } = drag;
    event.preventDefault();
    event.stopImmediatePropagation();
    finish();
    if (Math.abs(delta) >= .1) resize({ kind: 'word.resizeTableColumn', tableId, column, delta, measuredColumns });
  }, { signal, capture: true });
  for (const type of ['lostpointercapture', 'pointercancel'] as const) {
    root.addEventListener(type, event => { if (drag?.pointer === event.pointerId) finish() }, { signal });
  }
  window.addEventListener('keydown', event => {
    if (drag && event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      finish();
    }
  }, { signal, capture: true });
  root.addEventListener('scroll', updateGuide, { signal });
  signal.addEventListener('abort', finish, { once: true });
}
