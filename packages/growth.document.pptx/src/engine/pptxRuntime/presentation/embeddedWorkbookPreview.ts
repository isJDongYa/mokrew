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
import type { ChartWorkbookAst } from '@mokrew/document/drawing/chart-workbook';
import { sheetAddress, sheetColumn } from '@mokrew/document/sheet-layout';
import { pptxPictureCanvas } from './pictureRaster.js';

export type EmbeddedWorkbookEdit = Readonly<{
  part: string;
  preview: string;
  owner: string;
  originalPreview: string;
  relationshipId: string;
  relationshipType: string;
  workbook: ChartWorkbookAst;
  changes: readonly { sheet: string; cell: string; value: number | string }[];
}>;

// A bounded value preview, independent of the host spreadsheet application.
// Do not display cached formula results after a dependency may have changed.
export function workbookPreview(edit: EmbeddedWorkbookEdit) {
  const focus = edit.changes.at(-1);
  if (!focus) throw new Error('PPTX workbook preview requires a changed cell');
  const sheet = edit.workbook.sheets.find(s => s.name === focus.sheet);
  const address = sheetAddress(focus.cell);
  if (!address || !sheet) throw new Error('Invalid PPTX workbook preview address: ' + focus.cell);
  const row = Math.max(1, address.row - 4), column = Math.max(1, address.column - 2);
  const g = pptxPictureCanvas(956, 504);
  g.fillStyle = '#185945';
  g.fillRect(0, 0, 956, 504);
  g.font = 'bold 21px sans-serif';
  g.fillStyle = '#fff';
  g.fillText(sheet.name + '  ·  ' + focus.cell, 16, 31, 924);
  g.font = '18px sans-serif';
  for (let i = -1; i < 9; ++i) for (let j = -1; j < 6; ++j) {
    const x = 56 + 150 * j, y = 90 + 46 * i;
    const label = sheetColumn(column + j);
    const id = label + (row + i);
    const data = sheet.cells[id];
    const content = i < 0 ? j < 0 ? '' : label : j < 0 ? String(i + row)
      : data?.formula ? 'ƒx' : String(data?.value ?? '').replace(/[\r\n\t]+/gu, ' ');
    g.fillStyle = i < 0 || j < 0 ? '#e5eeea' : id === focus.cell ? '#b9ebd2' : '#fff';
    g.fillRect(x, y, 149, 45);
    g.fillStyle = '#163729';
    g.fillText(content.length > 18 ? content.slice(0, 17) + '…' : content, Math.max(0,x) + 6, y + 30, j < 0 ? 43 : 136);
  }
  return g.canvas.encodeSync('png');
}
