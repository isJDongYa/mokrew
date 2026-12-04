import { element } from './dom.js';

type Address = { row: number; column: number };
type Group = Address & { collapsed: boolean };
type Total = { index: number; start: number; end: number; kind: 'grand' | 'subtotal' };
export type PivotPresentation = { groups: Group[]; rowTotals: Total[]; columnTotals: Total[] };

function totalIndex(totals: Total[] = []) {
  const byAxis = new Map<number, Total[]>();
  for (const total of totals) {
    const row = byAxis.get(total.index) ?? [];
    row.push(total);
    byAxis.set(total.index, row);
  }
  return byAxis;
}

const key = ({ row, column }: Address) => row + ':' + column;

export function indexSheetPivotPresentation(source: PivotPresentation | undefined) {
  return {
    groups: new Map((source?.groups ?? []).map(group => [key(group), group])),
    rowTotals: totalIndex(source?.rowTotals), columnTotals: totalIndex(source?.columnTotals),
  };
}

export function paintSheetPivotCell(target: HTMLElement, position: Address, view: ReturnType<typeof indexSheetPivotPresentation>,
  label: (zh: string, en: string) => string) {
  const within = (value: number) => (edge: Total) => edge.start <= value && value <= edge.end;
  const row = view.rowTotals.get(position.row)?.find(within(position.column));
  const column = view.columnTotals.get(position.column)?.find(within(position.row));
  if (row) target.dataset.pivotRowTotal = row.kind;
  else delete target.dataset.pivotRowTotal;
  if (column) target.dataset.pivotColumnTotal = column.kind;
  else delete target.dataset.pivotColumnTotal;
  const group = view.groups.get(key(position));
  target.toggleAttribute('data-pivot-group', !!group);
  if (!group) return;
  const mark = element('span', 'worksheet-pivot-group');
  mark.dataset.expanded = String(!group.collapsed);
  mark.setAttribute('role', 'img');
  mark.setAttribute('aria-label', group.collapsed ? label('组已折叠', 'Group collapsed') : label('组已展开', 'Group expanded'));
  mark.title = mark.getAttribute('aria-label') ?? '';
  return mark;
}
