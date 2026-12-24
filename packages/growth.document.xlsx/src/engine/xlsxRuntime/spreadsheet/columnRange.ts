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
import type {XlsxWorksheetColumnRangeModel} from './spreadsheetTypes.js';

export function columnRangeCommand(sheetId: string, min: number, max: number,
  range: XlsxWorksheetColumnRangeModel) {
  const {width, styleIndex, hidden, bestFit, customWidth, phonetic, collapsed, outlineLevel} = range;
  return {
    kind: 'sheet.setColumnProperties' as const, sheetId, min, max,
    ...(width !== undefined && {width}),
    ...(styleIndex !== undefined && {styleIndex}),
    ...(hidden && {hidden}), ...(bestFit && {bestFit}), ...(customWidth && {customWidth}),
    ...(phonetic && {phonetic}), ...(collapsed && {collapsed}),
    ...(outlineLevel > 0 && {outlineLevel}),
  };
}
