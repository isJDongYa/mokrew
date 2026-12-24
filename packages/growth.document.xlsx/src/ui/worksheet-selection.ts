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
import type { SheetViewAnchor } from './sheet-view.js';
import { records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';

export function newWorksheetSelection(mutation: Fields, sheets: Fields[]): SheetViewAnchor | undefined {
  const [create, write, ...more] = mutation.kind === 'document.batch' ? list(mutation.commands) : [mutation];
  if (!create || !['workbook.createChartDashboard', 'workbook.addSheet', 'workbook.copySheet'].includes(text(create.kind))) return;
  const sheet = text(sheets.find(item => item.name === text(create.name).trim())?.id);
  if (!sheet) return;
  if (mutation.kind === 'document.batch' && (create.kind !== 'workbook.addSheet' ||
    more.some(step=>!['sheet.addChart','sheet.setColumnProperties'].includes(text(step.kind))||step.sheetId!==sheet)
    || write?.kind !== 'sheet.setRange' || write.sheet !== sheet || write.startCell !== 'A1')) return;
  const origin = { row: 1, column: 1 };
  return { sheet, active: origin, origin, extent: origin, additional: [] };
}
