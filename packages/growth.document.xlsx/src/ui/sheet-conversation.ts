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
import type { OfficeAnchor } from '@mokrew/contracts/references';
import { sheetRange } from '@mokrew/document/sheet-layout';
import type { SheetSelection } from './sheet-workbench.js';
import type { mountSheetView } from './sheet-view.js';
import { selectionContains } from './sheet-selection.js';

type Anchor = Extract<OfficeAnchor, { format: 'xlsx' }>;

export function sheetConversationAnchor(target: Element, sheetTarget?: SheetSelection): Anchor | undefined {
  if (!sheetTarget) return;
  const formula = target.matches('.worksheet-formula-input');
  const cell = target.closest<HTMLElement>('td[data-cell]');
  if (formula) {
    return { format: 'xlsx', sheet: sheetTarget.sheet, ranges: [sheetTarget.cell] };
  } else if (cell?.dataset.cell) {
    const row = Number(cell.dataset.row), column = Number(cell.dataset.column);
    const ranges = sheetTarget.ranges?.length ? sheetTarget.ranges : [sheetTarget.range];
    const withinSelection = ranges.some(value => {
      const range = sheetRange(value);
      return range && selectionContains(range, row, column);
    });
    return { format: 'xlsx', sheet: sheetTarget.sheet, ranges: withinSelection ? [...ranges] : [cell.dataset.cell] };
  }
  return undefined;
}

export function revealSheetAnchor(anchor: Anchor, view?: Pick<ReturnType<typeof mountSheetView>, 'restoreSelection'>): boolean {
  if (!view) return false;
  const [first, ...additional] = anchor.ranges.flatMap(address => sheetRange(address) ?? []);
  if (!first) return false;
  view.restoreSelection({ sheet: anchor.sheet, active: first.start, origin: first.start, extent: first.end, additional });
  return true;
}
