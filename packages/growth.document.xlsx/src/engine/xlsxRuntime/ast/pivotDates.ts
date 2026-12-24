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
import type { ToolSheet } from '../spreadsheet/spreadsheetTypes.js';
import type { PivotValue } from '../spreadsheet/gridEdits.js';
import type { XlsxSerialDateTime, XlsxDateSystem } from '../spreadsheet/dateSerial.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { xlsxSerialToDateTime } from '../spreadsheet/dateSerial.js';
import { formatXlsxCellReference } from '../spreadsheet/cellReference.js';

const monthLabels=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const quarterLabels=['Q1','Q2','Q3','Q4'];
export const pivotDateUnits=new Set(['months','quarters','years']);

export function findPivotDateFields(source: Pick<ToolSheet,'cells'|'cellPresentations'>,range: XlsxCellRangeReference,fields: readonly {index:number}[],lastRow=range.end.row) {
  const typedDates=new Set(source.cells.filter(cell=>cell.content?.kind==='date').map(cell=>cell.reference));
  return fields.flatMap((field,index)=>{
    const column=range.start.column+index;
    for(let row=range.start.row+1;row<=lastRow;row++){
      const cell=formatXlsxCellReference({row,column});
      const temporal=source.cellPresentations.get(cell)?.temporal;
      if(temporal?.kind!=='calendar' && (!temporal || !('value' in temporal) || !('kind' in temporal.value) || temporal.value.kind!=='calendar') &&
          !typedDates.has(cell)) return [];
    }
    return [field.index];
  });
}

function calendarIso(calendar: Extract<XlsxSerialDateTime,{kind:'calendar'}>) {
  const pad=(value: number,places=2)=>String(value).padStart(places,'0');
  const second=pad(calendar.second)+(calendar.nanosecond?'.'+pad(calendar.nanosecond,9).replace(/0+$/u,''):'');
  return pad(calendar.year,4)+'-'+pad(calendar.month)+'-'+pad(calendar.day)+'T'+pad(calendar.hour)+':'+pad(calendar.minute)+':'+second;
}

export function pivotDateValue(value: PivotValue,dateSystem:XlsxDateSystem): Extract<PivotValue,{kind:'date'}> {
  if(value.kind==='date') return value;
  if(value.kind==='number') {
    const calendar=xlsxSerialToDateTime(value.value,dateSystem);
    if(calendar.kind==='calendar') return {kind:'date',value:calendarIso(calendar)};
  }
  throw new Error('Pivot date grouping requires genuine calendar dates in every source row');
}

export function planPivotDateGrouping(field:number,unit:string,records:readonly (readonly PivotValue[])[]) {
  if(!Number.isInteger(field)||!pivotDateUnits.has(unit)||!records.length) throw new Error('Select a valid pivot date field');
  const dates=records.map(record=>{
    const cell=record[field];
    if (cell?.kind!=='date') throw new Error('Pivot date grouping requires genuine calendar dates in every source row');
    return cell.value;
  }).sort();
  const start=dates[0];
  const end=dates.at(-1);
  if (!start || !end) throw new Error('Select a valid pivot date field');
  const firstYear=Number(start.slice(0,4));
  const lastYear=Number(end.slice(0,4));
  const names=unit==='months'?monthLabels:unit==='quarters'?quarterLabels:
    Array.from({length:lastYear-firstYear+1},(_,index)=>String(firstYear+index));
  if(names.length>1000) throw new Error('The pivot date group exceeds 1,000 periods');
  const labels=['<'+start.slice(0,10),...names,'>'+end.slice(0,10)];
  const memo=new Map(dates.map(date=>{
    const month=Number(date.slice(5,7))-1;
    const year=Number(date.slice(0,4));
    const caption=unit==='months'?names[month]:unit==='quarters'?names[Math.floor(month/3)]:String(year);
    return [date,caption];
  }));
  return {field,unit,start,end,labels,
    label:(value: PivotValue): Extract<PivotValue,{kind:'text'}>=>{
      const caption=value.kind==='date'?memo.get(value.value):undefined;
      if (caption===undefined) throw new Error('Select a valid pivot date field');
      return {kind:'text',value:caption};
    },
    position:(value: PivotValue)=>value.kind==='text'?labels.indexOf(value.value):-1};
}
