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
import { isList } from '../spreadsheet/array.js';
import type { DocumentTarget } from '@mokrew/contracts/document-engine';
import { documentTarget } from '@mokrew/contracts/document-review';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';

export interface WorkbookTrial {
  readonly target: Readonly<DocumentTarget>;
  readonly cells: readonly {sheetId:string;cell:string}[];
}

const limit=1024;
export function trialInput(request:WorkbookTrial) {
  const target=documentTarget(request.target);
  if (!isList(request.cells) || !request.cells.length || request.cells.length>limit)
    throw new RangeError('试算需指定 1 至 1024 个工作簿单元格');
  const cells=request.cells.map(({sheetId,cell})=>{
    if(typeof sheetId!=='string'||!sheetId||typeof cell!=='string'||cell.length>16)
      throw new TypeError('工作簿试算地址无效');
    return {sheetId,cell:formatXlsxCellReference(parseXlsxCellReference(cell))};
  });
  return {target,cells};
}
