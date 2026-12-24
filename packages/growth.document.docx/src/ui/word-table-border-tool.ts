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
import type { WordCommand, WordTableBorderEdit } from '../engine/docxRuntime/wordTypes.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import type { WordTablePen } from './word-table-border-panel.js';
import { wordCell } from './word-table-selection.js';

export type WordTableBorderMode = 'draw' | 'erase';

const sides = [
  { edge: 'left', opposite: 'right', dx: -1, dy: 0, vertical: true },
  { edge: 'right', opposite: 'left', dx: 1, dy: 0, vertical: true },
  { edge: 'top', opposite: 'bottom', dx: 0, dy: -1, vertical: false },
  { edge: 'bottom', opposite: 'top', dx: 0, dy: 1, vertical: false },
] as const;

type Edge = { tableId: string; side: typeof sides[number]; cell: HTMLTableCellElement; peer?: HTMLTableCellElement; box: DOMRect };
type Side = Edge['side']['edge'];
type Patch = { tableId: string; cellId: string; borders: Partial<Record<Side, WordTableBorderEdit>> };

export function mountWordTableBorderTool(root: HTMLElement, signal: AbortSignal, options: {
  mode: () => WordTableBorderMode | undefined;
  pen: WordTablePen;
  exit: () => void;
  commit: (command: WordCommand<'word.patchTableCellBorders' | 'word.splitTableCell' | 'document.batch'>) => void;
}) {
  const layer = element('div', 'word-table-border-preview');
  const ink = () => options.pen.border ?? { style:'single', color:'#405A73', size:.75 };
  layer.setAttribute('aria-hidden', 'true');
  let gesture: { pointer: number; table: string; edges: Map<string, Edge>; origin: Edge; x: number; movedAway?:boolean } | undefined;
  let frame = 0;
  let latest: PointerEvent | undefined;

  function hit(event: PointerEvent): Edge | undefined {
    const { clientX: x, clientY: y } = event;
    const surface = root.ownerDocument;
    const target = surface.elementFromPoint(x, y);
    if (!target || !root.contains(target) || target.closest('button,input,select,[data-word-picture],[data-word-graphic]')) return;
    const cell = wordCell(target) ?? sides.map(side => wordCell(surface.elementFromPoint(x + 4 * side.dx, y + 4 * side.dy))).find(Boolean);
    if (!cell?.dataset.wordCell || cell.closest('[data-word-repeated-header],[data-word-row-fragment]')) return;
    const table = cell.closest<HTMLElement>('table[data-word-table]');
    const tableId = table?.dataset.wordTable;
    if (!tableId || gesture && gesture.table !== tableId) return;
    const box = cell.getBoundingClientRect();
    const distance = (side: typeof sides[number]) => Math.abs((side.vertical ? x : y) - box[side.edge]);
    const side = sides.reduce((closest, candidate) => distance(candidate) < distance(closest) ? candidate : closest);
    if (distance(side) > 5) return;
    const px = side.vertical ? box[side.edge] + 2 * side.dx : Math.max(box.left + 2, Math.min(x, box.right - 2));
    const py = side.vertical ? Math.max(box.top + 2, Math.min(y, box.bottom - 2)) : box[side.edge] + 2 * side.dy;
    const next = wordCell(surface.elementFromPoint(px, py));
    const peer = next && next !== cell && next.closest('table[data-word-table]') === table ? next : undefined;
    if (peer?.closest('[data-word-repeated-header],[data-word-row-fragment]')) return;
    if (peer) {
      const rect = peer.getBoundingClientRect();
      const aligns = side.vertical ? Math.abs(box.top - rect.top) + Math.abs(box.bottom - rect.bottom)
        : Math.abs(box.left - rect.left) + Math.abs(box.right - rect.right);
      if (aligns > 2) return;
    }
    return { cell, ...optionalField('peer', peer), tableId, side, box };
  }

  function divider(event:PointerEvent){
    if(!gesture||options.mode()!=='draw')return;
    const {origin:{cell,side,box},x}=gesture;
    if(side.vertical||cell.colSpan>1||cell.rowSpan>1||x<box.left+12||x>box.right-12)return;
    // A drag along a border continues to paint existing edges.
    if(Math.abs(event.clientX-x)>8)gesture.movedAway=true;
    if(gesture.movedAway)return;
    const depth=side.edge==='top'?event.clientY-box.top:box.bottom-event.clientY;
    if(depth<8||depth>box.height+8)return;
    return {x,box,ratio:(x-box.left)/box.width,complete:depth>=box.height-5};
  }

  function show(event: PointerEvent): void {
    const mode = options.mode();
    if (!mode) return;
    const split=divider(event);
    if(split){
      const line=element('span');
      Object.assign(line.style,{left:split.x+'px',top:split.box.top+'px',width:'0',height:split.box.height+'px',
        borderLeft:(split.complete?'2px solid ':'1px dashed ')+ink().color});
      layer.replaceChildren(line);
      layer.dataset.wordTableBorderPreview='split';
      root.append(layer);
      return;
    }
    const edge = hit(event);
    root.toggleAttribute('data-word-table-border-hit', Boolean(edge));
    if (edge && gesture) gesture.edges.set(edge.cell.dataset.wordCell + ':' + edge.side.edge, edge);
    const preview = gesture?.edges.values() ?? (edge ? [edge] : []);
    layer.replaceChildren(...Array.from(preview, item => {
      const line = element('span');
      const { box, side } = item;
      Object.assign(line.style, { left: (side.vertical ? box[side.edge] : box.left) + 'px',
        top: (side.vertical ? box.top : box[side.edge]) + 'px', width: (side.vertical ? 2 : box.width) + 'px',
        height: (side.vertical ? box.height : 2) + 'px' });
      if (mode==='draw') {
        const {size,color,style}=ink();
        const stroke=style==='single'||style==='thick'?'solid':style;
        const width=Math.max(style==='double'?3:1,size*4/3);
        line.style.background='transparent';
        line.style[side.vertical?'width':'height']='0';
        line.style[side.vertical?'borderLeft':'borderTop']=width+'px '+stroke+' '+color;
      }
      return line;
    }));
    layer.dataset.wordTableBorderPreview = mode;
    if (layer.childElementCount) root.append(layer);
    else layer.remove();
  }

  function clear(): void {
    const pointer = gesture?.pointer;
    gesture = undefined;
    latest = undefined;
    cancelAnimationFrame(frame);
    frame = 0;
    layer.remove();
    delete root.dataset.wordTableBorderHit;
    if (pointer !== undefined && root.hasPointerCapture(pointer)) root.releasePointerCapture(pointer);
  }

  root.addEventListener('pointermove', event => {
    if (!options.mode()) return;
    event.stopImmediatePropagation();
    latest = event;
    if (!frame) frame = requestAnimationFrame(() => {
      frame = 0;
      if (latest) show(latest);
    });
  }, { signal, capture: true });
  root.addEventListener('pointerdown', event => {
    if (!options.mode() || event.button !== 0) return;
    const edge = hit(event);
    if (!edge) {
      // Hand ordinary text clicks back to the paper without consuming the first click.
      if (event.target instanceof Element && event.target.closest('p[data-paragraph]')) options.exit();
      return;
    }
    event.preventDefault();
    event.stopImmediatePropagation();
    gesture = { pointer: event.pointerId, table: edge.tableId, edges: new Map<string, Edge>(),origin:edge,x:event.clientX };
    root.setPointerCapture(event.pointerId);
    show(event);
  }, { signal, capture: true });
  root.addEventListener('pointerup', event => {
    const mode = options.mode();
    if (!mode || event.button !== 0) return;
    event.stopImmediatePropagation();
    if (gesture?.pointer !== event.pointerId) return;
    const split=divider(event);
    if(split){
      const cellId=gesture.origin.cell.dataset.wordCell,tableId=gesture.table;
      clear();
      if(split.complete&&cellId)options.commit({kind:'word.splitTableCell',tableId,cellId,columns:2,rows:1,columnRatio:split.ratio});
      return;
    }
    show(event);
    const changes = new Map<string, Patch>();
    const property = mode === 'erase' ? { style: 'nil' } : ink();
    function apply(cell: HTMLTableCellElement | undefined, side: Side, tableId: string): void {
      const cellId = cell?.dataset.wordCell;
      if (!cellId) return;
      const patch: Patch = changes.get(cellId) ?? { tableId, cellId, borders: {} };
      patch.borders[side] = property;
      changes.set(cellId, patch);
    }
    for (const edge of gesture.edges.values()) {
      apply(edge.cell, edge.side.edge, edge.tableId);
      apply(edge.peer, edge.side.opposite, edge.tableId);
    }
    clear();
    const commands = [...changes.values()].map<WordCommand<'word.patchTableCellBorders'>>(({ tableId, cellId, borders }) =>
      ({ kind: 'word.patchTableCellBorders', tableId, cellId, borders }));
    if (commands.length) options.commit(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands });
  }, { signal, capture: true });
  root.addEventListener('pointerleave', () => { if (!gesture) clear() }, { signal });
  root.addEventListener('scroll', clear, { signal });
  for (const type of ['pointercancel', 'lostpointercapture'] as const) root.addEventListener(type, clear, { signal });
  window.addEventListener('blur', clear, { signal });
  window.addEventListener('keydown', event => {
    if (!options.mode() || event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    options.exit();
  }, { signal, capture: true });
  signal.addEventListener('abort', clear, { once: true });
  return clear;
}
