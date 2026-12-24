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
import { element } from '@mokrew/workbench/ui/elements';
import { isList, object as obj, records as list, stringValue as text, numeric as number, solidColor as color, type Fields } from '@mokrew/contracts/field-values';
import { officePoints as points } from '@mokrew/workbench/ui/values';
import { resolveWordTableBorders, type WordTableCellBorderSource } from './word-table-borders.js';
import { constrainWordTableRows, wordTableCellContent, wordTableGap, wordTableSize } from './word-table-appearance.js';
import { applyWordContextSpacing } from './word/render/word-pages.js';

function wordTableAppearance(node: HTMLElement, source: Fields, fallback: Fields = {}): void {
  const shading = obj(source.shading);
  const fill = color(shading.pattern === 'solid' ? shading.color ?? shading.fill : shading.fill);
  if (fill) node.style.backgroundColor = fill;
  const borders = obj(source.borders);
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const border = obj(borders[side] ?? fallback[side]);
    if (!border.style) continue;
    const stroke = String(border.style);
    if (stroke === 'nil' || stroke === 'none') {
      node.style.setProperty('border-' + side, '0');
      continue;
    }
    const style = stroke === 'double' || stroke === 'triple' ? 'double'
      : stroke.toLowerCase().includes('dash') ? 'dashed' : stroke === 'dotted' ? 'dotted' : 'solid';
    node.style.setProperty('border-' + side, (points(border.size) || '0.5pt') + ' ' + style + ' ' + (color(border.color) || 'currentColor'));
  }
}

type TableOptions = {
  story: boolean;
  printing: boolean;
  nested: boolean;
  wordNodes: Map<string, Fields>;
  appendReview(node: HTMLElement | null, revisions: unknown): void;
  children(blocks: Fields[], autoHeight: boolean): HTMLElement[];
};

export function renderWordTable(block: Fields, options: TableOptions) {
  const { story, printing, nested, wordNodes, appendReview } = options;
  const table = element('table', 'grid-table');
  if (typeof block.bidiVisual === 'boolean') table.dir = block.bidiVisual ? 'rtl' : 'ltr';
  if (typeof block.wordAltChunkPath === 'string') table.dataset.wordAltChunk = block.wordAltChunkPath;
  if (!story && typeof block.id === 'string') { table.dataset.wordTable = block.id; if (!printing) wordNodes.set(block.id, block) }
  if (text(block.caption).trim()) table.setAttribute('aria-label', text(block.caption));
  if (text(block.description).trim()) table.setAttribute('aria-description', text(block.description));
  wordTableAppearance(table, block);
  const borders = obj(block.borders);
  const rows = list(block.rows);
  const widths = isList(block.columnWidths) ? block.columnWidths : [];
  wordTableSize(table, block, widths, nested);
  const cellBorders = new Map<HTMLTableCellElement, WordTableCellBorderSource>();
  let previousMerges = new Map<string, HTMLTableCellElement>();
  const firstDataRow = rows.findIndex(row => row.repeatHeader !== true);
  for (const [index, row] of rows.entries()) {
    const tr = element('tr');
    if (!story && typeof row.id === 'string') { tr.dataset.wordRow = row.id; if (!printing) wordNodes.set(row.id, row) }
    const header = firstDataRow < 0 || index < firstDataRow;
    if (header) tr.dataset.wordRepeatHeader = '';
    if (typeof row.cantSplit === 'boolean') tr.dataset.wordCanSplit = String(!row.cantSplit);
    if (row.heightRule === 'exact') tr.dataset.wordRowHeightRule = 'exact';
    if (row.heightRule !== 'auto' && typeof row.height === 'number') tr.style.height = points(row.height);
    const nextMerges = new Map<string, HTMLTableCellElement>();
    let column = number(row.gridBefore);
    const before = wordTableGap(row.gridBefore, row.widthBefore);
    if (before) tr.append(before);
    for (const cell of list(row.cells)) {
      const span = Math.max(1, number(cell.colSpan ?? cell.gridSpan));
      const key = column + ':' + span;
      column += span;
      const started = cell.verticalMerge === 'continue' ? previousMerges.get(key) : undefined;
      if (started) {
        started.rowSpan++;
        nextMerges.set(key, started);
        const border=cellBorders.get(started);
        if (border) border.last = { cell, row };
        continue;
      }
      const td = element(header ? 'th' : 'td');
      // The visual column order does not reverse the paragraphs inside a cell.
      if (block.bidiVisual === true) td.dir = 'ltr';
      if (!story && typeof cell.id === 'string') { td.dataset.wordCell = cell.id; if (!printing) wordNodes.set(cell.id, cell) }
      td.dataset.wordColumn = String(column - span);
      td.colSpan = span;
      cellBorders.set(td, { cell, row });
      wordTableAppearance(td, cell, {
        top: index > 0 ? borders.insideHorizontal : undefined, bottom: index < rows.length - 1 ? borders.insideHorizontal : undefined,
        left: (block.bidiVisual ? column < widths.length : column > span) ? borders.insideVertical : undefined,
        right: (block.bidiVisual ? column > span : column < widths.length) ? borders.insideVertical : undefined,
      });
      const blocks = list(cell.blocks);
      const children = options.children(blocks, row.heightRule === 'auto' || typeof row.height !== 'number');
      applyWordContextSpacing(blocks.filter(block => block.inParagraph !== true), children, true);
      wordTableCellContent(td, cell, children);
      if (!children.length) td.textContent = text(cell.text);
      appendReview(td.querySelector('p') ?? td, cell.reviewMarkers);
      tr.append(td);
      if (cell.verticalMerge === 'restart') nextMerges.set(key, td);
    }
    const after = wordTableGap(row.gridAfter, row.widthAfter);
    if (after) tr.append(after);
    appendReview(tr.querySelector('p') ?? tr.cells[0] ?? null, row.reviewMarkers);
    table.append(tr);
    previousMerges = nextMerges;
  }
  appendReview(table.querySelector('p') ?? table.rows[0]?.cells[0] ?? null, block.reviewMarkers);
  resolveWordTableBorders(table, block, cellBorders, !printing && !story);
  constrainWordTableRows(table);
  return table;
}
