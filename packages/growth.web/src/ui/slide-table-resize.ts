import { element } from './dom.js';
import { numeric, object, officeLabel, records } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { slideShapeBounds, trackPointer } from './slide-canvas-controls.js';
import { slidePointerCoordinates } from './slide-canvas-geometry.js';
import type { Workbench } from './web.js';

export function mountSlideTableResize(app: Workbench, node: HTMLElement, table: HTMLTableElement, surface: HTMLElement,
  slide: Fields, shape: Fields, signal: AbortSignal, blocked: () => boolean,
  select: () => void, commit: (command: Fields) => void): void {
  const bounds = slideShapeBounds(shape);
  const locks = object(shape.locks);
  if (bounds.width <= 0 || bounds.height <= 0 || locks.noResize) return;
  const cols = records(shape.columns);
  const rows = records(shape.rows);
  const widths = cols.map(column => numeric(column.width));
  const heights = rows.map(row => numeric(row.height));
  const total = (values: number[]) => values.reduce((sum, value) => sum + value, 0);
  const width = total(widths), height = total(heights);
  if (!width || !height) return;
  const rtl = table.dir === 'rtl';
  const position = (tracks: number[], index: number, total: number) =>
    tracks.slice(0, index).reduce((sum, size) => sum + size, 0) / total * 100;
  const x = (index: number) => Math.abs((rtl ? 100 : 0) - position(widths, index, width));
  const y = (index: number) => position(heights, index, height);
  const layer = element('div', 'office-slide-table-edges');
  const preview = element('div', 'office-slide-table-edge-preview');
  const axisLabel = (column: boolean, index: number) => column
    ? officeLabel(app, ['调整第 ' + (index + 1) + ' 列宽', 'Resize column ' + (index + 1)])
    : officeLabel(app, ['调整第 ' + (index + 1) + ' 行高', 'Resize row ' + (index + 1)]);

  function boundary(column: boolean, index: number, start: number, end: number) {
    const tracks = column ? widths : heights;
    const logical = tracks[index]!;
    const adjacent = tracks[index + 1]!;
    if (logical <= 0 || adjacent <= 0) return;
    const fixedFrame = column || Boolean(locks.noMove || locks.noChangeAspect);
    const handle = element('button', 'office-slide-table-edge');
    handle.type = 'button';
    handle.tabIndex = -1;
    handle.dataset.tableEdge = column ? 'column' : 'row';
    handle.dataset.index = String(index);
    handle.setAttribute('aria-label', axisLabel(column, index));
    const at = column ? x(index + 1) : y(index + 1);
    const place = (offset: number) => {
      preview.style[column ? 'left' : 'top'] = offset + '%';
      preview.dataset.tableEdge = column ? 'column' : 'row';
      if (!preview.isConnected) layer.append(preview);
    };
    handle.style[column ? 'left' : 'top'] = at + '%';
    handle.style[column ? 'top' : 'left'] = Math.min(start, end) + '%';
    handle.style[column ? 'height' : 'width'] = Math.abs(end - start) + '%';
    layer.append(handle);
    const min = Math.min(12_700 * 4, logical, adjacent);
    const clamp = (value: number) => Math.round(Math.max(min - logical,
      Math.min(fixedFrame ? adjacent - min : 2_000_000_000 - logical, value)));
    const resize = (delta: number) => {
      if (!delta) return;
      const base = { slideId: slide.id, shapeId: shape.id };
      if (column) {
        commit({ kind: 'document.batch', commands: [
          { ...base, kind: 'presentation.setTableColumnWidth', columnId: cols[index]!.id, width: logical + delta },
          { ...base, kind: 'presentation.setTableColumnWidth', columnId: cols[index + 1]!.id, width: adjacent - delta },
        ] });
        return;
      }
      const next = fixedFrame
        ? { ...base, kind: 'presentation.setTableRowHeight', rowId: rows[index + 1]!.id, height: adjacent - delta }
        : { ...base, kind: 'presentation.setShapeTransform', bounds: {
          ...bounds, height: Math.max(1, Math.round(bounds.height * (height + delta) / height)),
        } };
      commit({ kind: 'document.batch', commands: [
        { ...base, kind: 'presentation.setTableRowHeight', rowId: rows[index]!.id, height: logical + delta }, next,
      ] });
    };
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0 || blocked()) return;
      event.preventDefault();
      event.stopPropagation();
      select();
      const basis = slidePointerCoordinates(node, surface);
      const units = column ? width / (node.offsetWidth || 1) : height / (node.offsetHeight || 1);
      const sign = column && rtl ? -1 : 1;
      const delta = (next: PointerEvent) => {
        const point = new DOMPoint(next.clientX - event.clientX, next.clientY - event.clientY, 0, 0).matrixTransform(basis);
        return clamp((column ? point.x : point.y) * units * sign);
      };
      trackPointer(event, signal, next => {
        place(at + delta(next) * sign / (column ? width : height) * 100);
      }, next => {
        preview.remove();
        if (next) resize(delta(next));
      });
    }, { signal });
    handle.addEventListener('click', event => event.stopPropagation(), { signal });
  }

  for (const [rowIndex, row] of rows.entries()) {
    for (const [columnIndex, cell] of records(row.cells).entries()) {
      if (cell.horizontalMerge || cell.verticalMerge) continue;
      const lastColumn = Math.min(cols.length, columnIndex + Math.max(1, numeric(cell.columnSpan)));
      const lastRow = Math.min(rows.length, rowIndex + Math.max(1, numeric(cell.rowSpan)));
      if (lastColumn < cols.length) boundary(true, lastColumn - 1, y(rowIndex), y(lastRow));
      if (lastRow < rows.length) boundary(false, lastRow - 1, x(columnIndex), x(lastColumn));
    }
  }
  node.append(layer);
}
