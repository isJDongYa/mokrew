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
import { optionalField } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import { isDeepStrictEqual } from 'node:util';
import { parseXlsxCellReference, parseXlsxCellRangeReference, formatXlsxCellReference } from '../spreadsheet/cellReference.js';
import { transformXlsxGridItem } from '../spreadsheet/referenceTransform.js';
import { cellAt } from '../ast/gridIndex.js';

type Address = {sheetId:string; cell:string};
type Point = {row:number; column:number};
type Grid = { worksheets:ReadonlyMap<string,{cells:readonly (Point & {content?:unknown; formula?:unknown})[]}> };
export type CellHandles = ReadonlyMap<string, Address>;
type Operation = Partial<Record<'sheetId'|'sourceSheetId'|'destinationSheetId'|'sourceCell'|'destinationCell'|'range'|'direction'|'paste',string>>
  & {kind:string; count?:number; beforeRow?:number; beforeColumn?:number; startRow?:number; startColumn?:number; before?:number; overwrite?:boolean; preconditions?:Array<Address & {handle?:string; locator?:string; exists?:boolean; content?:unknown; formula?:unknown}>};

export function lookupCell(ast:Grid,addr:Address) {
  const sheet = ast.worksheets.get(addr.sheetId);
  if (sheet) return cellAt(sheet.cells,parseXlsxCellReference(addr.cell));
  return undefined;
}

export function checkCellConditions(ast:Grid, command:Operation, handles:CellHandles, locator?:(sheetId:string,cell:string)=>string) {
  const conditions = command.preconditions;
  if (conditions === undefined) return;
  if (!isList(conditions) || conditions.length > 1000) throw new TypeError('Invalid XLSX preconditions');
  for (const item of conditions) {
    if (!item || typeof item.sheetId !== 'string' || typeof item.cell !== 'string' ||
        !['handle','locator','exists','content','formula'].some(field => Object.hasOwn(item,field)))
      throw new TypeError('Invalid XLSX cell precondition');
    const actual = lookupCell(ast,item);
    const bound = item.handle && handles.get(item.handle);
    if (!ast.worksheets.has(item.sheetId) ||
        item.locator !== undefined && (!locator || item.locator!==locator(item.sheetId,item.cell)) ||
        item.handle !== undefined && (!bound || bound.cell !== item.cell || bound.sheetId !== item.sheetId) ||
        item.exists !== undefined && item.exists !== !!actual ||
        item.content !== undefined && !isDeepStrictEqual(item.content,actual?.content ?? null) ||
        item.formula !== undefined && !isDeepStrictEqual(item.formula,actual?.formula ?? null))
      throw Object.assign(new Error('XLSX cell precondition failed'),{code:'XLSX_PRECONDITION',sheetId:item.sheetId,cell:item.cell});
  }
}

// Handles are allocated only for observed cells. An overwritten destination
// loses its previous handle. Copy never transfers the original identity.
function transform(addr:Address, command:Operation):Address|undefined {
  const {kind} = command;
  if (kind.startsWith('sheet.copy') && ['formats','validation','comments'].includes(command.paste ?? '')) return addr;
  const point:Point = parseXlsxCellReference(addr.cell);
  if (/^sheet\.(?:move|copy)(?:Range|Cell)$/u.test(kind)) {
    const from=command.range ?? command.sourceCell;
    if (!from || !command.destinationCell || !command.destinationSheetId) return addr;
    const {start,end} = parseXlsxCellRangeReference(from);
    const origin = parseXlsxCellReference(command.destinationCell);
    const inArea = (base:Point) => point.row >= base.row && point.row <= base.row+end.row-start.row
      && point.column >= base.column && point.column <= base.column+end.column-start.column;
    if (kind.startsWith('sheet.move') && command.sourceSheetId === addr.sheetId && inArea(start))
      return {sheetId:command.destinationSheetId,cell:formatXlsxCellReference({
        row:origin.row+point.row-start.row,column:origin.column+point.column-start.column})};
    if (command.destinationSheetId === addr.sheetId && inArea(origin)) return;
  }
  if (addr.sheetId !== command.sheetId) return addr;
  const match = /^sheet\.(move|delete|insert)(Rows|Columns|Cells)$/u.exec(kind);
  if (match) {
    const [,mutation,unit] = match;
    const axis = unit === 'Rows' || unit === 'Cells' && ['up','down'].includes(command.direction??'') ? 'row' : 'column';
    const other = axis === 'column' ? 'row' : 'column';
    let count = command.count;
    let start = mutation === 'insert' ? (axis === 'row' ? command.beforeRow : command.beforeColumn)
      : (axis === 'row' ? command.startRow : command.startColumn);
    if (unit === 'Cells') {
      if (!command.range) return addr;
      const area = parseXlsxCellRangeReference(command.range);
      if (point[other] < area.start[other] || point[other] > area.end[other]) return addr;
      start = area.start[axis];
      count = area.end[axis]-area.start[axis]+1;
    }
    if(typeof start!=='number'||count===undefined ||
      mutation!=='move' && mutation!=='insert' && mutation!=='delete')throw new TypeError('Invalid XLSX grid transform');
    const value = transformXlsxGridItem(point[axis],{axis,mutation,start,count,...optionalField('before', command.before),...optionalField('overwrite', command.overwrite)});
    if (value === undefined) return;
    return {sheetId:addr.sheetId,cell:formatXlsxCellReference({...point,[axis]:value})};
  }
  if (['sheet.sortRange','sheet.removeDuplicates','sheet.textToColumns','sheet.categorizedSubtotal'].includes(kind)) {
    if (!command.range) return;
    const {start,end} = parseXlsxCellRangeReference(command.range);
    if (point.row >= start.row && point.row <= end.row && point.column >= start.column && point.column <= end.column) return;
  }
  return addr;
}

export function advanceHandles(handles:CellHandles, command:Operation, ast:Grid) {
  if (!handles.size) return handles;
  const current = new Map<string,Address>();
  for (const [id, address] of handles) {
    const next = transform(address,command);
    if (next && lookupCell(ast,next)) current.set(id,next);
  }
  return current;
}
