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
  const width = object(cell.width);
  if (width.type === 'percent' && numeric(width.value) > 0) cellNode.style.width = numeric(width.value) + '%';
  const margins = object(cell.margins);
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const padding = points(margins[side]);
    if (padding) cellNode.style.setProperty('padding-' + side, padding);
  }
  const diagonals = [['diagonalDown','top right'],['diagonalUp','bottom right']].flatMap(([name, corner])=>{
    const line = object(object(cell.borders)[name!]);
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
  if (['tbRl', 'tbRlV', 'tbLrV', 'btLr'].includes(String(cell.textDirection))) {
    const vertical = element('div', 'word-vertical-cell');
    vertical.style.writingMode = cell.textDirection === 'tbLrV' || cell.textDirection === 'btLr' ? 'vertical-lr' : 'vertical-rl';
    vertical.style.textOrientation = cell.textDirection === 'tbRlV' || cell.textDirection === 'tbLrV' ? 'upright' : 'mixed';
    if (cell.textDirection === 'btLr') vertical.style.transform = 'rotate(180deg)';
    vertical.append(...children);
    for(const run of vertical.querySelectorAll<HTMLElement>('[data-word-east-vertical]'))
      run.dataset.wordEastVerticalInColumn='';
    cellNode.append(vertical);
  } else cellNode.append(...children);
}
