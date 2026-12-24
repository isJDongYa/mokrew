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
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetCellWritable, type SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import type { XlsxFormulaEnvironment } from '../spreadsheet/formulaInformation.js';
import { selectionRanges } from './selectionView.js';

type Cell = { reference:string; row:number; column:number; formula?:{kind:string}; formulaMembership?:unknown };
type Worksheet = { cells:readonly Cell[]; opaqueSource?:boolean; protection?:{sheet?:boolean}; protectedRanges?:SheetProtectionRanges;
  cellPresentations?:ReadonlyMap<string,{resolvedStyle?:{protection?:{locked?:boolean}}}> };
type Workbook = { workbook:import('../spreadsheet/calculationTypes.js').CalendarWorkbook;
  worksheets:ReadonlyMap<string,Worksheet & import('../spreadsheet/calculationTypes.js').CalculationSheet>;
  sharedStrings?:import('../spreadsheet/calculationTypes.js').StringTable };

export function planXlsxFormulaFreeze(ast:Workbook,request:DocumentFields,formulaEnvironment?:XlsxFormulaEnvironment) {
  const ranges=selectionRanges(request.ranges);
  const id=request.sheet;
  const sheet=typeof id==='string' ? ast.worksheets.get(id) : undefined;
  if(!sheet||sheet.opaqueSource||typeof id!=='string') throw new Error('XLSX worksheet is unavailable');
  const formulas=sheet.cells.filter(cell=>cell.formula && ranges.some(({start,end})=>cell.row>=start.row && cell.row<=end.row
    && cell.column>=start.column && cell.column<=end.column));
  if(formulas.length>1000) throw new RangeError('Select at most 1,000 formula cells');
  const eligible=formulas.filter(cell=>cell.formula?.kind==='normal'&&!cell.formulaMembership&&sheetCellWritable(
    sheet.protection?.sheet===true,sheet.protectedRanges??[],cell.row,cell.column,
    sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.protection?.locked!==false));
  const values:{cell:string;value:number}[]=[];
  if(eligible.length) {
    const calculated=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings ?? [],
      {references:eligible.map(cell=>[id,cell.reference]),preserveUnavailable:false,skipDataTables:true,...optionalField('formulaEnvironment', formulaEnvironment)});
    const unavailable=new Set(calculated.unavailable);
    for(const cell of eligible) {
      const key=id+'!'+cell.reference;
      if(unavailable.has(key)||calculated.dynamicRanges.has(key)) continue;
      const value=calculated.value(id,cell.reference);
      if(value?.kind==='number'&&Number.isFinite(value.value)) values.push({cell:cell.reference,value:value.value});
    }
  }
  return {values, skipped:formulas.length-values.length,
    commands:values.map(entry=>({kind:'sheet.setCell',sheet:id,...entry}))};
}
