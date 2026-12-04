import { element } from './dom.js';
import { numeric, object } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

const points = (value: unknown) => typeof value === 'number' && Number.isFinite(value) ? value + 'pt' : '';

export function wordTableSize(table: HTMLTableElement, block: Fields, columns: readonly unknown[]): void {
  const fixed = block.layout === 'fixed';
  table.dataset.wordTableLayout = fixed ? 'fixed' : 'autofit';
  table.style.tableLayout = fixed ? 'fixed' : 'auto';
  const width = object(block.width);
  const total = columns.reduce<number>((sum, value) => sum + numeric(value), 0);
  if (width.type === 'points') table.style.width = points(width.value);
  else if (width.type === 'percent') table.style.width = numeric(width.value) + '%';
  else if (fixed && total > 0) table.style.width = total + 'pt';
  if (typeof block.indent === 'number') table.style.marginInlineStart = points(block.indent);
  if (block.alignment === 'center') table.style.marginInline = 'auto';
  else if (block.alignment === 'right') table.style.marginInlineStart = 'auto';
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
  const margins = object(cell.margins);
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const padding = points(margins[side]);
    if (padding) cellNode.style.setProperty('padding-' + side, padding);
  }
  if (cell.verticalAlign === 'center') cellNode.style.verticalAlign = 'middle';
  else if (cell.verticalAlign === 'bottom' || cell.verticalAlign === 'top') cellNode.style.verticalAlign = cell.verticalAlign;
  if (typeof cell.textDirection === 'string') cellNode.dataset.wordTextDirection = cell.textDirection;
  if (['tbRl', 'tbRlV', 'tbLrV', 'btLr'].includes(String(cell.textDirection))) {
    const vertical = element('div', 'word-vertical-cell');
    vertical.style.writingMode = cell.textDirection === 'tbLrV' || cell.textDirection === 'btLr' ? 'vertical-lr' : 'vertical-rl';
    vertical.style.textOrientation = cell.textDirection === 'tbRlV' || cell.textDirection === 'tbLrV' ? 'upright' : 'mixed';
    if (cell.textDirection === 'btLr') vertical.style.transform = 'rotate(180deg)';
    vertical.append(...children);
    cellNode.append(vertical);
  } else cellNode.append(...children);
}
