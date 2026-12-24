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
import { isObject } from '@mokrew/contracts/field-values';
import { missingArrayProblem } from '../spreadsheet/missingArray.js';
import {sheetCellWritable,type SheetProtectionRanges} from '@mokrew/document/sheet-layout';
import {parseXlsxCellReference} from '@mokrew/document/xlsx/cell-reference';
import {resolveXlsxCellFormat} from '../spreadsheet/styles.js';
import {XLSX_WORKSHEET_PROTECTION_BOOLEAN_FIELDS} from '../spreadsheet/worksheetReview.js';
import {rowOffset} from './gridIndex.js';
import type {Worksheet,XlsxReadAst} from './agentView.js';

export type WorkbookAccess={
  documentProperties?:{custom?:readonly {name:string;value:unknown}[]};
  security?:{protection?:{lockStructure?:boolean;lockWindows?:boolean;lockRevision?:boolean}};
};
export type ProtectedRanges=readonly (SheetProtectionRanges[number]&{
  id?:string;name?:string;source?:string;deletedReference?:boolean;
  referenceFlags?:Readonly<Record<'adjust'|'adjusted'|'edited'|'split',boolean>>;
})[];

export const workbookIsFinal=(book:WorkbookAccess)=>
  !!book.documentProperties?.custom?.some(p=>p.name==='_MarkAsFinal'&&p.value===true);

// Allowlist capability flags. Password records, security descriptors and
// unrelated custom properties stay in the private workbook representation.
export function workbookAccess(book:WorkbookAccess){
  const p=book.security?.protection;
  return {final:workbookIsFinal(book),protection:{
    lockStructure:p?.lockStructure===true,lockWindows:p?.lockWindows===true,lockRevision:p?.lockRevision===true,
  }};
}

export function sheetProtectionFlags(value:unknown){
  const flags:Record<string,boolean>={};
  if(isObject(value)){
    for(const name of [...XLSX_WORKSHEET_PROTECTION_BOOLEAN_FIELDS,'content']){
      const flag=value[name];
      if(typeof flag==='boolean')flags[name]=flag;
    }
  }
  return flags;
}

export function protectedRangeSummary(entry:ProtectedRanges[number]){
  return {id:entry.id,name:entry.name,rangeCount:entry.ranges.length,
    requiresAuthorization:!!entry.verifier||!!entry.securityDescriptors?.length,
    ...(entry.source==='x14'&&{source:'x14',referenceFlags:entry.referenceFlags}),
    ...(entry.deletedReference&&{deletedReference:true})};
}

// Each sqref can contain many rectangles. Count references, not just
// records, against the caller's page limit and avoid expanding coordinates.
export function* protectedRangeRows(ranges:ProtectedRanges){
  for(const entry of ranges){
    const summary=protectedRangeSummary(entry);
    // Both an empty list and #REF! are legal in x14. Keep their record IDs
    // discoverable without inventing a writable cell for either case.
    if(!entry.ranges.length)yield {...summary,reference:null};
    for(const reference of entry.ranges)yield {...summary,reference};
  }
}

export function cellAccess(ast:XlsxReadAst,sheet:Worksheet,point:{row:number;column:number;reference:string},
  locked=sheet.cellPresentations?.get(point.reference)?.resolvedStyle?.protection?.locked){
  const active=!!sheet.protection?.sheet;
  if(active&&locked===undefined){
    const row=sheet.rows[rowOffset(sheet.rows,point.row)];
    const inherited=row?.index===point.row&&row.customFormat ? row.styleIndex : undefined;
    const column=sheet.columnRanges?.findLast(item=>item.min<=point.column&&item.max>=point.column);
    locked=resolveXlsxCellFormat(ast.textResources?.styles,inherited??column?.styleIndex??0).protection?.locked!==false;
  }
  const protectedCell=!sheetCellWritable(active,sheet.protectedRanges??[],point.row,point.column,locked);
  const final=workbookIsFinal(ast.workbook);
  return {protectedCell,final,availability:ast.source?.signatureParts.length?'signed':final?'final':
    protectedCell || missingArrayProblem(ast)?'protected':'requires-command-check'};
}

export const pivotLocked=(protection?:{sheet?:boolean;pivotTables?:boolean})=>
  !!protection?.sheet&&protection.pivotTables!==false;

// A shared cache can rewrite several reports, including old output and
// filter headers beyond the next report's extent. Check each target sheet.
export function assertPivotWrites(ast:XlsxReadAst,sheet:Worksheet,writes:Iterable<{cell:string}, void, void>){
  if(!sheet.protection?.sheet)return;
  if(pivotLocked(sheet.protection))
    throw Object.assign(new Error('工作表受保护，无法修改数据透视表。'),{code:'XLSX_PROTECTED'});
  for(const {cell} of writes){
    if(cellAccess(ast,sheet,{reference:cell,...parseXlsxCellReference(cell)}).protectedCell)
      throw Object.assign(new Error('工作表受保护，单元格 '+cell+' 已锁定。'),{code:'XLSX_PROTECTED'});
  }
}

type FormulaSheet={
  protection?:{sheet?:boolean};
  cellPresentations?:ReadonlyMap<string,{resolvedStyle?:{protection?:{hidden?:boolean}}}>;
};
export function formulaRestricted(sheet:FormulaSheet|undefined,address:string) {
  return !!(sheet?.protection?.sheet&&sheet.cellPresentations?.get(address)?.resolvedStyle?.protection?.hidden);
}

// Drop formula text and derived parser details at the read boundary. Neither
// the source AST nor the internal calculation cache is changed.
export function authorizedPreviewCell<T extends {ref:string}>(sheet:FormulaSheet|undefined,cell:T):T{
  if(!formulaRestricted(sheet,cell.ref))return cell;
  const result={...cell};
  for(const key of ['formula','formulaBarValue','formulaDiagnostic','offlineFormula','calculationIssue'])
    Reflect.deleteProperty(result,key);
  return result;
}
