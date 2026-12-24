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
import {
  choice, either, finite, flag, list, nullable, optional, reader, shape, strings, text,
} from '@mokrew/contracts/response-checks';
import type { SheetLayout, SheetPageBoundary, SheetPrintPage } from '@mokrew/document/sheet-layout';
import type { SheetTextStyle } from '@mokrew/xlsx-shared/text-layout';
import type { Cell, SheetRows } from './sheet-cell.js';
import type { SheetNoteAnchor } from './sheet-note-bubble.js';
import type { GridTypeface } from './sheet-screen.js';

const label = optional(text);
const number = optional(finite);
const bool = optional(flag);
const scalar = optional(nullable(either(text, finite, flag)));

export const readSheetLayout = reader(optional(shape<SheetLayout>({
  defaultRowHeight: number, defaultColumnWidth: number, baseColumnWidth: number, columnDigitWidth: number,
  rows: optional(list(shape({ row: finite, height: number, hidden: bool }))),
  columns: optional(list(shape({ min: finite, max: finite, width: number, hidden: bool }))),
})), 'worksheet dimensions');

export const readGridTypeface = reader(optional(shape<GridTypeface>({
  name: label, size: number, fixedHeight: bool,
  ruler: optional(shape({ scale: finite, digitWidth: finite, minimumHeight: finite })),
})), 'worksheet typeface');

const point = shape({ row: finite, column: finite, rowOffset: finite, columnOffset: finite });
const isNoteAnchor = shape<SheetNoteAnchor>({ from: point, to: point });
export function noteAnchor(value: unknown) {
  return isNoteAnchor(value) ? value : undefined;
}

const textFields = {
  fontFamily: label, fontSize: number, fontWeight: number, fontStyle: label, color: label, textDecoration: label,
  doubleUnderline: bool, verticalAlign: label, textAlign: label, whiteSpace: label, textRotation: number,
  horizontalMode: label, indent: number, shrinkToFit: bool, readingOrder: number,
};
const textStyle = optional(shape<SheetTextStyle>(textFields));
const style = optional(shape<NonNullable<Cell['style']>>({
  ...textFields, backgroundColor: label, background: label, backgroundImage: label, bold: bool, locked: bool,
  horizontal: label, wrapText: bool, borderTop: label, borderRight: label, borderBottom: label, borderLeft: label,
  fontVerticalAlign: label, numberFormat: label, underlineStyle: label, conditionalUnderline: label, conditionalStrike: bool,
  diagonalBorder: optional(shape({ up: flag, down: flag, style: text, color: text, width: finite })),
}));
const visual = either(
  shape({ kind: choice('dataBar'), gradient: bool, percentage: finite, color: text, showValue: flag }),
  shape({ kind: choice('iconSet'), iconSet: text, iconIndex: finite, iconCount: finite, showValue: flag }),
  shape({ kind: choice('colorScale'), color: text }),
);
const time = { hour: finite, minute: finite, second: finite, nanosecond: finite };
const date = { year: finite, month: finite, day: finite };
const temporalValue = either(
  shape({ kind: choice('calendar'), ...date, ...time }),
  shape({ kind: choice('excel1900LeapDay'), year: choice(1900), month: choice(2), day: choice(29), ...time }),
  shape({ kind: choice('timeOnly'), ...time }),
  shape({ negative: flag, days: finite, hours: finite, minutes: finite, seconds: finite, nanoseconds: finite }),
);
const cacheState = choice('cached', 'pending');
export const isGridCell = shape<Cell>({
  ref: text, row: finite, column: finite, value: scalar, rawValue: scalar, formula: label, formulaBarValue: label,
  style, textKind: label, occupied: bool,
  richText: optional(shape({
    runs: list(shape({ text, style: textStyle })),
    pronunciations: optional(list(shape({
      start: finite, end: finite, text, style: textStyle, alignment: label, type: label,
    }))),
  })),
  cellControl: optional(shape({ kind: choice('checkbox'), checked: nullable(flag), defaultChecked: nullable(flag) })),
  temporal: optional(shape({ kind: text, serial: number, value: optional(temporalValue) })),
  dataType: optional(shape({ type: text, icon: optional(shape({ value: text, visible: flag })) })),
  styleDiagnostic: optional(shape({ code: choice('invalid-style-index'), value: text, styleCount: finite, fallback: finite })),
  calculationIssue: optional(shape({ state: cacheState, name: text, code: text, source: text, dependency: label })),
  offlineFormula: optional(shape({ state: cacheState, sources: strings })),
  hyperlink: optional(shape({
    ref: label, kind: text, target: label, location: label, tooltip: label, display: label, activation: label, localPath: label,
  })),
  cellImage: optional(shape({ resourceId: text, alt: label, displayMode: number })),
  conditionalFormatting: optional(shape({
    ruleIds: strings, matchedRuleIds: strings, style, visuals: optional(list(visual)),
  })),
});

export type CellDifference = { cell: string; kind: 'different' | 'only-here' | 'only-other' };
type GridWindow = {
  rows: SheetRows; mergeAnchors?: Cell[]; textNeighbors?: Cell[]; differences?: CellDifference[];
  pageBreaks?: SheetPageBoundary[]; printPages?: SheetPrintPage[];
};
export const readGridWindow = reader(shape<GridWindow>({
  rows: list(shape({ index: finite, cells: list(isGridCell) })),
  mergeAnchors: optional(list(isGridCell)), textNeighbors: optional(list(isGridCell)),
  differences: optional(list(shape({ cell: text, kind: choice('different', 'only-here', 'only-other') }))),
  pageBreaks: optional(list(shape({ axis: choice('row', 'column'), position: finite, start: finite, stop: finite, manual: flag }))),
  printPages: optional(list(shape({ number: finite, top: finite, bottom: finite, left: finite, right: finite }))),
}), 'worksheet grid');
