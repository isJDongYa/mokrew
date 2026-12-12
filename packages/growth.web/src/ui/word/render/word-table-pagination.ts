import { planWordParagraphSplit } from './word-paragraph-flow.js';
import { layoutWordTabs } from './word-tabs.js';

export type WordTableGeometry = { width: number; columns: number[] };

export function wordTableGeometry(table: HTMLTableElement): WordTableGeometry {
  const columns = [...table.querySelectorAll(':scope > colgroup > col')].map(col => col.getBoundingClientRect().width);
  return { width: table.getBoundingClientRect().width, columns };
}

export function wordTableStartHeight(rows: HTMLTableRowElement[], heights: number[]): number {
  const firstData = rows.findIndex(row => !row.hasAttribute('data-word-repeat-header'));
  if (firstData < 0) return heights.reduce((sum, height) => sum + height, 0);
  const row = rows[firstData]!;
  const prefix = heights.slice(0, firstData).reduce((sum, height) => sum + height, 0);
  if (row.dataset.wordCanSplit === 'false' || [...row.cells].some(cell => cell.rowSpan > 1)) return prefix + (heights[firstData] ?? 0);
  const start = Math.max(0, ...[...row.cells].map(cell => {
    const first = cell.firstElementChild;
    if (!first) return 0;
    const style = getComputedStyle(first);
    const actual = first.getBoundingClientRect().height;
    const line = parseFloat(style.lineHeight) || parseFloat(style.fontSize) * 1.35 || 16;
    const content = first instanceof HTMLElement && first.tagName === 'P' && !first.hasAttribute('data-word-keep-lines')
      ? Math.min(actual, line * (first.dataset.wordWidowControl === 'false' ? 1 : 2)) : actual;
    const box = getComputedStyle(cell);
    const space = (parseFloat(box.paddingTop) || 0) + (parseFloat(box.paddingBottom) || 0)
      + (parseFloat(style.marginTop) || 0) + (parseFloat(style.marginBottom) || 0);
    return content + space;
  }));
  return prefix + Math.min(heights[firstData] ?? start, start);
}

export function wordTableFragment(table: HTMLTableElement, geometry?: WordTableGeometry): HTMLTableElement {
  const fragment = table.cloneNode(false) as HTMLTableElement;
  const columns = table.querySelector(':scope > colgroup')?.cloneNode(true) as HTMLElement | undefined;
  if (columns) fragment.append(columns);
  if (geometry?.columns.length && geometry.width > 0) {
    fragment.style.width = geometry.width + 'px';
    fragment.style.tableLayout = 'fixed';
    for (const [index, column] of [...(columns?.children ?? [])].entries()) {
      const width = geometry.columns[index];
      if (width && column instanceof HTMLElement) column.style.width = width + 'px';
    }
  }
  return fragment;
}

type SplitParagraph = NonNullable<ReturnType<typeof planWordParagraphSplit>>;

export function planWordTableRowSplit(table: HTMLTableElement, row: HTMLTableRowElement, geometry: WordTableGeometry,
  probe: HTMLElement, room: number) {
  if (room < 12 || [...row.cells].some(cell => cell.rowSpan > 1 || cell.querySelector(':scope > .word-vertical-cell'))) return;
  const measurement = wordTableFragment(table, geometry);
  const sampled = row.cloneNode(true) as HTMLTableRowElement;
  sampled.style.height = '';
  for (const cell of sampled.cells) cell.style.verticalAlign = 'top';
  measurement.append(sampled);
  probe.append(measurement);
  try {
    layoutWordTabs(measurement);
    const top = sampled.getBoundingClientRect().top;
    const pieces = [...row.cells].map((cell, index) => {
      const test = sampled.cells[index]!;
      const metrics = getComputedStyle(test);
      const measure = (name: string) => parseFloat(metrics.getPropertyValue(name)) || 0;
      const stop = top + room - measure('padding-bottom') - measure('border-bottom-width');
      const width = test.getBoundingClientRect().width - measure('padding-left') - measure('padding-right')
        - measure('border-left-width') - measure('border-right-width');
      const children = [...cell.children].filter((node): node is HTMLElement => node instanceof HTMLElement);
      const parts: HTMLElement[] = [];
      let cut: SplitParagraph | undefined;
      for (const [position, child] of children.entries()) {
        const display = test.children[position]!;
        const box = display.getBoundingClientRect();
        const margin = parseFloat(getComputedStyle(display).marginBottom) || 0;
        if (box.bottom + margin <= stop + .05) {
          parts.push(child);
          continue;
        }
        if (child.tagName === 'P' && width > 0 && stop - box.top > 10 && !child.hasAttribute('data-word-keep-lines')) {
          const next = child.nextSibling;
          cut = planWordParagraphSplit(child, probe, width, stop - box.top, child.dataset.wordWidowControl === 'false' ? 1 : 2, parts.length > 0);
          cell.insertBefore(child, next);
        }
        break;
      }
      return { parts, cut, count: children.length };
    });
    if (!pieces.some(({ parts, cut }) => parts.length > 0 || cut)
        || pieces.every(({ parts, cut, count }) => parts.length === count && !cut)) return;
    for (const [index, cell] of [...sampled.cells].entries()) {
      const { parts, cut } = pieces[index]!;
      cell.replaceChildren(...parts.map(part => part.cloneNode(true)), ...(cut ? [cut.preview.cloneNode(true)] : []));
    }
    const height = sampled.getBoundingClientRect().height;
    if (height <= 0 || height > room + .5) return;
    return {
      preview: sampled,
      height,
      take() {
        const head = row.cloneNode(false) as HTMLTableRowElement;
        head.style.height = row.style.height = '';
        head.dataset.wordRowFragment = row.dataset.wordRowFragment ? 'continuation' : 'start';
        row.dataset.wordRowFragment = 'continuation';
        for (const [index, cell] of [...row.cells].entries()) {
          const { parts, cut } = pieces[index]!;
          const leading = cell.cloneNode(false) as HTMLTableCellElement;
          leading.style.verticalAlign = cell.style.verticalAlign = 'top';
          leading.append(...parts, ...(cut ? [cut.take()] : []));
          head.append(leading);
        }
        return head;
      },
    };
  } finally { measurement.remove() }
}

export function measureWordTableContinuation(table: HTMLTableElement, row: HTMLTableRowElement, geometry: WordTableGeometry, probe: HTMLElement,
  naturalHeight = false): number {
  const measurement = wordTableFragment(table, geometry);
  const replica = row.cloneNode(true) as HTMLTableRowElement;
  if (naturalHeight) replica.style.height = '';
  measurement.append(replica);
  probe.append(measurement);
  try {
    layoutWordTabs(measurement);
    return replica.getBoundingClientRect().height;
  } finally { measurement.remove() }
}
