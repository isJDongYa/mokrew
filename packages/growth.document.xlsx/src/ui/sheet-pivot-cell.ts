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
import { button, element } from '@mokrew/workbench/ui/elements';

type Address = { row: number; column: number };
type Group = Address & { collapsed: boolean };
type Toggle = Address & {pivotId:string;rowIndex:number};
type Total = { index: number; start: number; end: number; kind: 'grand' | 'subtotal' };
export type PivotPresentation = { groups: Group[]; rowTotals: Total[]; columnTotals: Total[]; toggles?:Toggle[] };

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
    toggles: new Map((source?.toggles ?? []).map(group=>[key(group),group])),
    rowTotals: totalIndex(source?.rowTotals), columnTotals: totalIndex(source?.columnTotals),
  };
}

export function paintSheetPivotCell(target: HTMLElement, position: Address, view: ReturnType<typeof indexSheetPivotPresentation>,
  label: (zh: string, en: string) => string,toggle?:(source:Toggle,collapsed:boolean)=>void) {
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
  const action=view.toggles.get(key(position));
  const title = group.collapsed ? label('组已折叠','Group collapsed') : label('组已展开','Group expanded');
  const mark = toggle && action ? button(group.collapsed ? label('展开组','Expand group') : label('折叠组','Collapse group'),
    event=>{event.stopPropagation(); toggle(action,!group.collapsed)},undefined,'worksheet-pivot-group') : element('span','worksheet-pivot-group');
  mark.dataset.expanded = String(!group.collapsed);
  mark.replaceChildren();
  if (mark instanceof HTMLButtonElement) {
    mark.setAttribute('aria-expanded',String(!group.collapsed));
    mark.title=mark.getAttribute('aria-label') ?? title;
  } else {
    mark.setAttribute('role','img');
    mark.setAttribute('aria-label',title);
    mark.title=toggle ? title+' · '+label('此布局无法切换组','This layout cannot toggle the group') : title;
  }
  return mark;
}
