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
import { isNumberList, isSheetList, isSheetRecord, isStringList } from './sheet-inputs.js';
import {sheetRange,sheetColumn} from '@mokrew/document/sheet-layout';
import type { Fields } from '@mokrew/contracts/field-values';

const preference='sheet.generateGetPivotData';
export const generatePivotReference=()=>localStorage.getItem(preference)!=='off';
export const togglePivotReference=()=>localStorage.setItem(preference,generatePivotReference()?'off':'on');

const literal=(v:unknown)=>typeof v==='number'||typeof v==='boolean'?String(v).toUpperCase():'"'+String(v).replaceAll('"','""')+'"';

// When the report cannot identify a unique measure/member tuple, keep the
// ordinary reference. A displayed cell label is not an authoritative key.
export function pivotReference(report:Fields|undefined,position:{row:number;column:number},qualifier:string){
  if(!report||!generatePivotReference()||!isStringList(report.names)||typeof report.reference!=='string')return;
  const bounds=sheetRange(report.reference);
  const location=report.location;
  const measure=report.names[Number(report.valueField)];
  if(!bounds||!isSheetRecord(location)||!measure||report.valueField==null||report.measureCount!==1||report.grouped)return;
  const values=[literal(measure),qualifier+'$'+sheetColumn(bounds.start.column)+'$'+bounds.start.row];
  for(const axis of ['row','column'] as const){
    const first:number=Number(axis==='row'?location.firstDataRow:location.firstDataColumn);
    const index=position[axis]-bounds.start[axis]-first;
    if(!Number.isInteger(index)||index<0)return;
    const indexes=report[axis+'Indexes'];
    if(!isNumberList(indexes)||indexes.length>1)return;
    if(!indexes.length)continue;
    const labels=report[axis+'Labels'],grand=report[axis+'GrandIndex'];
    if(index===grand)continue;
    const key=indexes[0];
    if(!isSheetList(labels)||labels[index]==null||key===undefined||!report.names[key])return;
    values.push(literal(report.names[key]),literal(labels[index]));
  }
  return 'GETPIVOTDATA('+values.join(',')+')';
}
