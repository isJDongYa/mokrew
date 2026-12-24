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
import { officePoints as points } from '@mokrew/workbench/ui/values';
import { element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, type Fields } from '@mokrew/contracts/field-values';
import { docxVerticalParagraph } from '@mokrew/docx-shared/reflow';

export function wordTableDirectionOption(value: unknown) {
  const flow = docxVerticalParagraph(String(value));
  if (!flow) return 'lrTb';
  if (flow.reverse) return 'btLr';
  if (flow.mode === 'vertical-lr') return 'tbLrV';
  return flow.orientation === 'upright' ? 'tbRlV' : 'tbRl';
}

export function wordTableSize(table: HTMLTableElement, block: Fields, columns: readonly unknown[], nested = false): void {
  const fixed = block.layout === 'fixed';
  table.dataset.wordTableLayout = fixed ? 'fixed' : 'autofit';
  table.style.tableLayout = fixed ? 'fixed' : 'auto';
  const width = object(block.width);
  const total = columns.reduce<number>((sum, value) => sum + numeric(value), 0);
  if (width.type === 'points') table.style.width = points(width.value);
  else if (width.type === 'percent') table.style.width = numeric(width.value) + '%';
  else if (fixed && total > 0) table.style.width = total + 'pt';
  if (columns.length) {
    // Absolute grid tracks force a minimum table width in CSS. For a fixed
    // percentage table, preserve the grid proportions as its parent resizes.
    const relative=fixed && width.type==='percent' && numeric(width.value)>0 && total>0 && columns.every(n=>numeric(n)>0);
    const group=element('colgroup');
    // In a nested AutoFit table the saved grid can describe an earlier,
    // wider host. Resolve explicit preferences in the parent's content box.
    // Leave unsized tracks free for intrinsic text, padding and colspan.
    const preferences = new Map<number, Fields>();
    if (nested && !fixed) for (const row of records(block.rows)) for (const cell of records(row.cells)) {
      if (numeric(cell.colSpan) > 1 || cell.verticalMerge === 'continue') continue;
      const index = numeric(cell.gridColumnIndex);
      const preferred = object(cell.width);
      if (numeric(preferred.value) > 0 && !preferences.has(index)) preferences.set(index, preferred);
    }
    for (const [index, column] of columns.entries()) {
      const col=element('col');
      if (nested && !fixed) {
        const preferred = preferences.get(index);
        if (preferred?.type === 'points') col.style.width = points(preferred.value);
        if (preferred?.type === 'percent') col.style.width = numeric(preferred.value) + '%';
      } else if (numeric(column)>0) col.style.width=relative ? (100*numeric(column)/total)+'%' : points(column);
      group.append(col);
    }
    table.append(group);
  }
  if (typeof block.indent === 'number') table.style.marginInlineStart = points(block.indent);
  const rtl = block.bidiVisual === true;
  if (rtl && block.alignment !== 'left') table.style.marginInlineEnd = 'auto';
  if (block.alignment === 'center') table.style.marginInline = 'auto';
  else if (block.alignment === (rtl ? 'left' : 'right')) table.style.marginInlineStart = 'auto';
  else if (!fixed && !block.floatingPosition && numeric(block.indent) > 0 &&
      (width.type === 'auto' || width.type === 'percent' && numeric(width.value) <= 100)) {
    // CSS percentages use the entire containing block. AutoFit must also
    // leave room for the table's leading indent, including in nested cells.
    table.style.maxInlineSize = 'max(0px, calc(100% - ' + points(block.indent) + '))';
  }
  if (numeric(block.cellSpacing) > 0) {
    table.style.borderCollapse = 'separate';
    table.style.borderSpacing = points(block.cellSpacing);
  }
}

export function wordTableGap(count: unknown, preferredWidth: unknown): HTMLTableCellElement | undefined {
  if (typeof count !== 'number' || count <= 0) return;
  const cell = element('td');
  cell.dataset.wordGridGap = '';
  cell.colSpan = count;
  cell.setAttribute('aria-hidden', 'true');
  cell.style.padding = '0';
  cell.style.border = '0';
  const width = object(preferredWidth);
  if (width.type === 'points') cell.style.width = points(width.value);
  else if (width.type === 'percent') cell.style.width = numeric(width.value) + '%';
  return cell;
}

export function wordTableCellContent(cellNode: HTMLTableCellElement, cell: Fields, children: HTMLElement[]): void {
  const width = object(cell.width);
  if (width.type === 'percent' && numeric(width.value) > 0) cellNode.style.width = numeric(width.value) + '%';
  const margins = object(cell.margins);
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const padding = points(margins[side]);
    if (padding) cellNode.style.setProperty('padding-' + side, padding);
  }
  const diagonals = ([['diagonalDown','top right'],['diagonalUp','bottom right']] as const).flatMap(([name, corner])=>{
    const line = object(object(cell.borders)[name]);
    if (!line.style || line.style === 'nil' || line.style === 'none') return [];
    const weight = Math.max(.25,numeric(line.size)/2);
    const ink = typeof line.color === 'string' && /^#?[0-9a-f]{6}$/iu.test(line.color) ? '#' + line.color.replace('#','') : 'currentColor';
    return ['linear-gradient(to '+corner+',transparent calc(50% - '+weight+'pt),'+ink+' 50%,transparent calc(50% + '+weight+'pt))'];
  });
  if (diagonals.length) cellNode.style.backgroundImage = diagonals.join(',');
  if (cell.fitText) cellNode.style.overflowWrap = 'anywhere';
  if (cell.verticalAlign === 'center') cellNode.style.verticalAlign = 'middle';
  else if (cell.verticalAlign === 'bottom' || cell.verticalAlign === 'top') cellNode.style.verticalAlign = cell.verticalAlign;
  if (typeof cell.textDirection === 'string') cellNode.dataset.wordTextDirection = cell.textDirection;
  const flow = docxVerticalParagraph(String(cell.textDirection));
  if (flow) {
    const vertical = element('div', 'word-vertical-cell');
    vertical.style.writingMode = flow.mode;
    vertical.style.textOrientation = flow.orientation;
    if (flow.reverse) vertical.style.transform = 'rotate(180deg)';
    vertical.append(...children);
    for(const run of vertical.querySelectorAll<HTMLElement>('[data-word-east-vertical]'))
      run.dataset.wordEastVerticalInColumn='';
    cellNode.append(vertical);
  } else cellNode.append(...children);
}

// HTML treats a table row height as a minimum. A Word exact-height row must
// instead retain all its editable paragraphs while clipping overflowing lines.
// Resolve after border conflict resolution so the available space matches the
// painted cell, leaving the shared-edge and fine-stroke overlays outside.
export function constrainWordTableRows(table: HTMLTableElement): void {
  const share = table.style.borderCollapse === 'separate' ? 1 : .5;
  for (const row of table.rows) {
    if (row.dataset.wordRowHeightRule !== 'exact' || !row.style.height) continue;
    for (const cell of row.cells) {
      if (cell.rowSpan !== 1 || cell.hasAttribute('data-word-grid-gap') ||
          cell.querySelector(':scope > .word-vertical-cell')) continue;
      const blocks = [...cell.childNodes].filter(node => !(node instanceof HTMLElement &&
        node.matches('[data-word-table-shared-border],[data-word-fine-stroke]')));
      if (!blocks.length) continue;
      const clip = element('div', 'word-exact-cell');
      const style = cell.style;
      const padding = (style.paddingTop || '5px') + ' - ' + (style.paddingBottom || '5px');
      const border = '(' + (style.borderTopWidth || '0px') + ' + ' + (style.borderBottomWidth || '0px') + ')';
      clip.style.maxHeight = 'max(0px, calc(' + row.style.height + ' - ' + padding + ' - ' + border + ' * ' + share + '))';
      clip.style.overflow = 'clip';
      clip.style.display = 'flow-root';
      clip.append(...blocks);
      cell.prepend(clip);
    }
  }
}
