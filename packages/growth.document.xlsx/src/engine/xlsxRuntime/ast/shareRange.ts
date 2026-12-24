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
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { planForeignClipboardPaste, readForeignClipboardSource } from './foreignClipboard.js';

type ForeignWorkbook = Parameters<typeof readForeignClipboardSource>[0];
type ForeignWorksheet = ForeignWorkbook['worksheets'] extends ReadonlyMap<string,infer Item> ? Item : never;
type ShareWorksheet = Omit<ForeignWorksheet,'columnRanges'> & {
  name:string; protection?:{sheet?:boolean};
  protectedRanges?:readonly {name:string;ranges:readonly string[];verifier?:{kind:string};securityDescriptors?:readonly string[]}[];
  columnRanges: readonly {min:number;max:number;styleIndex?:number;width?:number}[];
};
type Workbook = Omit<ForeignWorkbook,'workbook'|'worksheets'> & {workbook:ForeignWorkbook['workbook'] & {conformance:'strict'|'transitional'};worksheets:ReadonlyMap<string,ShareWorksheet>};
type OutputSession = {apply(command:DocumentFields):unknown; save():Uint8Array; close():void};

const targetSheet = 'workbook:sheet:1';
const normalize = (range:NonNullable<ReturnType<typeof sheetRange>>) => {
  const start = sheetColumn(range.start.column)+range.start.row;
  const end = sheetColumn(range.end.column)+range.end.row;
  return start===end?start:start+':'+end;
};
const sharedFileName = (value:string) => value.replace(/[\\/:*?"<>|\u0000-\u001F]/gu,'-').slice(0,110);

export function readXlsxRangeSharing(workbook:Workbook,request:DocumentFields,create:(name:string)=>OutputSession) {
  const sheetId = request.sheet;
  const sheet = typeof sheetId==='string' ? workbook.worksheets.get(sheetId) : undefined;
  const range = typeof request.range==='string' ? sheetRange(request.range) : undefined;
  if (!sheet || sheet.opaqueSource || !range || range.sheet!==undefined) throw new Error('Select a valid range on this worksheet');
  const reference = normalize(range);
  const permissions = (sheet.protectedRanges??[]).flatMap(item => {
    const intersections = item.ranges.filter(address => {
      const other = sheetRange(address);
      return other && range.start.row<=other.end.row && other.start.row<=range.end.row
        && range.start.column<=other.end.column && other.start.column<=range.end.column;
    });
    return intersections.length ? [{name:item.name,ranges:intersections,verifier:item.verifier?.kind,
      descriptors:item.securityDescriptors?.length??0}] : [];
  });
  const height = range.end.row-range.start.row+1;
  const width = range.end.column-range.start.column+1;
  if (request.action===undefined) return {reference,sheet:sheet.name,height,width,protectedSheet:sheet.protection?.sheet===true,
    permissions,exportable:height*width<=500};
  if (request.action!=='export') throw new Error('Unsupported range sharing action');
  const source = readForeignClipboardSource(workbook,{sheet:sheetId,range:reference});
  if (!source) throw new Error('Select a range of at most 500 cells to share');
  const name = sharedFileName(sheet.name)+'-'+reference.replace(':','-')+'.xlsx';
  const target = create(name);
  try {
    if (workbook.workbook.conformance==='strict' || source.cells.some(cell=>cell.content.kind==='date')) {
      target.apply({kind:'document.setConformance',conformance:'strict'});
    }
    if (source.dateSystem==='1904') target.apply({kind:'workbook.setProperties',dateSystem:'1904'});
    if (sheet.name!=='Sheet1') target.apply({kind:'workbook.renameSheet',sheetId:targetSheet,name:sheet.name});
    const paste = (mode:string) => planForeignClipboardPaste(source.dateSystem,{sheet:targetSheet,cell:'A1',source,mode}).commands;
    const columns = sheet.columnRanges.flatMap(column => {
      const min = Math.max(column.min,range.start.column);
      const max = Math.min(column.max,range.end.column);
      return min<=max&&column.width!==undefined ? [{kind:'sheet.setColumnProperties',sheetId:targetSheet,
        min:min-range.start.column+1,max:max-range.start.column+1,width:column.width,customWidth:true}] : [];
    });
    if (columns.length) target.apply({kind:'document.batch',commands:columns});
    target.apply({kind:'document.batch',commands:[...paste('values'),...paste('formats')]});
    return {name,base64:Buffer.from(target.save()).toString('base64'),reference};
  } finally { target.close() }
}
