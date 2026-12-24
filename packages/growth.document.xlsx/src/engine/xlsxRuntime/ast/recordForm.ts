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
import type { StructuralChange } from './structuralChange.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
type PreviewRow = {index:number;cells:import('../spreadsheet/spreadsheetTypes.js').PreviewCell[]};
import type { RecordAppendEdit } from '../spreadsheet/gridEdits.js';
import type { RecordTable } from './gridIndex.js';
import type { SpreadsheetSnapshot, ToolCell } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { createNodeMeta } from "@mokrew/document/metadata/metadata";
import { translateXlsxFormulaA1References } from "../spreadsheet/formulaReferences.js";

import {isList} from '../spreadsheet/array.js';
import type { RangeInput } from './dataToolsView.js';
import type { SpreadsheetDataToolView } from '../spreadsheet/spreadsheetTypes.js';
import {dataToolContext, splitContent } from './dataToolsView.js';
import { formatXlsxCellReference, MAX_XLSX_ROW, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { xlsxDateTimeToSerial, xlsxSerialToDateTime } from '../spreadsheet/dateSerial.js';
import { parseXlsxNumberFormat } from '../spreadsheet/numberFormat.js';

const address = (row: number, column: number) => formatXlsxCellReference({row,column});
const intersects = (a: XlsxCellRangeReference,b: XlsxCellRangeReference) => a.start.row <= b.end.row && a.end.row >= b.start.row
  && a.start.column <= b.end.column && a.end.column >= b.start.column;

export function planXlsxRecordForm(ast: SpreadsheetDataToolView, command: RangeInput) {
  const selected = dataToolContext(ast,command);
  const matched = selected.sheet.tables.filter((table) => intersects(parseXlsxCellRangeReference(table.range),selected.range));
  if (matched.length > 1) throw new Error('Select only one table for the data form');
  const table = matched[0];
  const context = table ? dataToolContext(ast,{...command,range:table.range}) : selected;
  const {sheet,range,cells,value,width} = context;
  if (table && (table.headerRowCount !== 1 || table.columns.some((column) => column.calculatedColumnFormula?.array))) {
    throw new Error('The data form requires one header row and scalar calculated columns');
  }
  const bodyEnd = range.end.row - (table?.totalsRowCount ?? 0);
  const row = bodyEnd + 1;
  const expansion = range.end.row + 1;
  const next = address(Math.min(expansion,MAX_XLSX_ROW),range.start.column);
  const destination = address(Math.min(row,MAX_XLSX_ROW),range.start.column);
  const moving = (cell: XlsxCellReference) => cell.column >= range.start.column && cell.column <= range.end.column
    && cell.row >= row && cell.row <= range.end.row;
  const typed = (cell: ToolCell|undefined) => cell && (cell.formula || cell.content || cell.metadata || cell.phonetic);
  const blockers: string[] = [];
  if (expansion > MAX_XLSX_ROW) blockers.push('The range already reaches the last worksheet row');
  else {
    const affected = parseXlsxCellRangeReference(`${destination}:${address(expansion,range.end.column)}`);
    if (sheet.mergedRanges?.some((merge) => intersects(parseXlsxCellRangeReference(merge.reference),affected))) {
      blockers.push('The record destination intersects a merged range');
    }
    if (sheet.tables.some((candidate) => candidate !== table && intersects(parseXlsxCellRangeReference(candidate.range),affected))) {
      blockers.push('The record destination intersects another table');
    }
    if (sheet.cells.some((cell: ToolCell) => (moving(cell) || cell.row === expansion && cell.column >= range.start.column
      && cell.column <= range.end.column) && (cell.formulaMembership || cell.formula && cell.formula.kind !== 'normal'))) {
      blockers.push('The record destination intersects a grouped formula');
    }
    const occupied = Array.from({length:width},(_,i) => address(expansion,range.start.column+i)).filter(ref => typed(cells.get(ref)));
    if (occupied.length) blockers.push('Worksheet cells below the source are occupied: '+occupied.join(', '));
  }
  if (sheet.protection?.sheet) blockers.push('The worksheet is protected');
  const dateSystem = ast.workbook.properties.dateSystem;
  const fields = Array.from({length:width},(_,index) => {
    const column = range.start.column + index;
    const columnModel = table?.columns[index];
    const header = columnModel?.name ?? value(address(range.start.row,column)).value;
    if (header === undefined || String(header).trim() === '') throw new Error('All data-form fields need a header: '+address(range.start.row,column));
    const from = address(bodyEnd,column);
    const previous = cells.get(from);
    const presentation = bodyEnd > range.start.row ? sheet.cellPresentations.get(from) : undefined;
    const code = presentation?.resolvedStyle.numberFormat.code ?? 'General';
    const tokens = itemAt(parseXlsxNumberFormat(code).sections, 0).tokens;
    const calendar = tokens.some(token => token.kind === 'dateTime' && ['y','d'].includes(token.symbol));
    const formula = columnModel?.calculatedColumnFormula?.text;
    const type = formula ? 'calculated' : previous?.content?.kind === 'boolean' ? 'logical'
      : previous?.content?.kind === 'date' || calendar ? 'date'
      : previous?.content?.kind === 'number' ? 'number' : 'text';
    return { index, column, header:String(header), type, formula, presentation,
      styleIndex: bodyEnd > range.start.row ? previous?.styleIndex ?? presentation?.effectiveStyleIndex : undefined, calendar };
  });
  const records: ({ row: number; values: (string | number | boolean | null)[]; })[] = [];
  for (let i=range.start.row+1;i<=bodyEnd;i+=1) {
    const values = fields.map(field => {
      const ref = address(i,field.column);
      const raw = value(ref);
      if (field.type === 'date' && raw.kind === 'number') {
        try {
          const date = xlsxSerialToDateTime(raw.value,dateSystem);
          if (date.kind !== 'timeOnly') return [String(date.year).padStart(4,'0'),String(date.month).padStart(2,'0'),String(date.day).padStart(2,'0')].join('-');
        } catch { /* Non-date serials still have a visible source value. */ }
      }
      return raw.kind === 'error' ? raw.code : raw.value ?? null;
    });
    records.push({ row:i, values });
  }
  return { sheet, range, table, fields, records, row, expansion, destination, next, blockers, moving, dateSystem };
}

export function readXlsxRecordForm(ast: SpreadsheetSnapshot, request: RangeInput) {
  const form = planXlsxRecordForm(ast,request);
  const {table,range,fields,records,destination,blockers} = form;
  return { range:range.reference, table:table && {name:table.displayName,range:table.range,
    headerRows:table.headerRowCount,totalRows:table.totalsRowCount},
    fields:fields.map(({index,header,type,formula})=>({index,header,type,formula})), records, destination, blockers };
}

type Form = ReturnType<typeof planXlsxRecordForm>;
export function xlsxRecordInputs(form: Form, values: readonly string[]) {
  const editable = form.fields.filter((field) => field.type !== 'calculated');
  if (!isList(values) || values.length !== editable.length || values.some(value => typeof value !== 'string')) {
    throw new TypeError('Supply one text input for each editable record field');
  }
  if (!values.some(value => value !== '')) throw new Error('Enter at least one value for the new record');
  let offset=0;
  return form.fields.map((field): import('../spreadsheet/gridEdits.js').ReportCell => {
    const cell = address(form.row,field.column);
    if (field.formula && form.table) return {cell,content:{kind:'blank'},formula:{kind:'normal',text:translateXlsxFormulaA1References(
      field.formula.replace(/^=/u,''),form.row-form.range.start.row-form.table.headerRowCount,0)}};
    try {
      const content = splitContent(itemAt(values, offset++),field.type);
      if (field.calendar && content.kind === 'date') {
        const [year,month,day] = content.iso.slice(0,10).split('-').map(Number);
        if (year===undefined || month===undefined || day===undefined) throw new Error('Invalid XLSX date components');
        return {cell,content:{kind:'number',value:xlsxDateTimeToSerial({year,month,day},form.dateSystem)}};
      }
      return {cell,content};
    } catch (error) {
      throw new Error(field.header + ' · ' + cell + ' · ' + (error instanceof Error ? error.message : String(error)));
    }
  });
}

export function prepareXlsxRecordAppend(ast: SpreadsheetSnapshot, form: Form) {
  const {sheet,range,table,row,expansion,fields,moving} = form;
  if (sheet.pages) throw Object.assign(new Error('This XLSX edit requires a fully loaded grid'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
  const selected = (cell: XlsxCellReference) => cell.column >= range.start.column && cell.column <= range.end.column && cell.row >= row && cell.row <= expansion;
  const presentations = new Map(sheet.cellPresentations);
  const cells = sheet.cells.filter((cell) => !selected(cell));
  const moved = sheet.cells.filter(moving);
  const changes: StructuralChange[] = [];
  const references = new Set<string>();
  for (const cell of sheet.cells.filter(selected)) {
    presentations.delete(cell.reference);
    references.add(cell.reference);
  }
  for (const cell of moved) {
    const ref = address(cell.row+1,cell.column);
    const source = sheet.cellPresentations.get(cell.reference);
    const styleIndex = cell.styleIndex ?? source?.effectiveStyleIndex;
    const formula = cell.formula && {...cell.formula,text:translateXlsxFormulaA1References(cell.formula.text,1,0)};
    const after = Object.freeze({...cell,id:`${sheet.id}:cell:${ref}`,reference:ref,row:cell.row+1,
      ...(styleIndex !== undefined ? {styleIndex} : {}),...(formula ? {formula:Object.freeze(formula)} : {})});
    cells.push(after);
    if (source) presentations.set(ref,Object.freeze({...source,reference:ref,row:cell.row+1}));
    const nodeId = `xlsx:cell:${sheet.id}:${ref}`;
    changes.push(Object.freeze({kind:'replace',nodeId,before:cell,after}));
    references.add(ref);
  }
  const styles: Record<string, number> = {};
  for (const field of fields) {
    const ref = address(row,field.column);
    const position = {reference:ref,row,column:field.column};
    const existing = sheet.cells.find((cell: ToolCell) => cell.reference === ref);
    const styleIndex = field.styleIndex ?? (!table ? existing?.styleIndex : undefined);
    if (styleIndex !== undefined) {
      styles[ref] = styleIndex;
      cells.push(Object.freeze({id:`${sheet.id}:cell:${ref}`,...position,styleIndex,storageType:'n',phonetic:false}));
    }
    const presentation = field.presentation ?? (!table ? sheet.cellPresentations.get(ref) : undefined);
    if (presentation) presentations.set(ref,Object.freeze({...presentation,...position}));
    references.add(ref);
  }
  const nextRange = table ? `${range.startCell}:${address(expansion,range.end.column)}` : undefined;
  const filterRange = table ? range.startCell+':'+address(row,range.end.column) : undefined;
  const expandTable = <T extends RecordTable>(item: T) => {
    if (!nextRange || !filterRange) return item;
    if (!item.filter) return Object.freeze({...item,range:nextRange});
    const {missingReference,...filter} = item.filter;
    return Object.freeze({...item,range:nextRange,filter:Object.freeze({...filter,reference:filterRange})});
  };
  const tables = !table ? sheet.tables : Object.freeze(sheet.tables.map((item) => item === table ? expandTable(item) : item));
  if (table) changes.push(Object.freeze({kind:'property',nodeId:`xlsx:table:${table.id}`,property:'range',before:table.range,...optionalField('after', nextRange)}));
  const worksheets = new Map(ast.worksheets);
  const meta = createNodeMeta({...ast.meta,dirtyState:'modified'});
  worksheets.set(sheet.id,Object.freeze({...sheet,cells:Object.freeze(cells.sort((a,b)=>a.row-b.row || a.column-b.column)),
    cellPresentations:presentations,tables,meta:createNodeMeta({...sheet.meta,dirtyState:'modified'})}));
  const workbook = ast.preview.workbook;
  const projected = workbook.sheets.map((item) => {
    if (item.id !== sheet.id) return item;
    const rows = new Map<number, PreviewRow>(item.rows.map((sourceRow)=>[sourceRow.index,{...sourceRow,cells:sourceRow.cells.filter((cell)=>!selected(cell))}]));
    for (const source of item.rows) {
      if (source.index < row || source.index >= expansion) continue;
      const target:PreviewRow = (rows.get(source.index+1) ?? {index:source.index+1,cells:[]});
      for (const cell of source.cells.filter(moving)) {
        const ref = address(cell.row+1,cell.column);
        const formula = cell.formula && translateXlsxFormulaA1References(cell.formula,1,0);
        target.cells.push({...cell,ref,row:cell.row+1,...(formula?{formula,formulaBarValue:'='+formula}:{})});
      }
      rows.set(target.index,target);
    }
    return Object.freeze({...item,
      rows:Object.freeze([...rows.values()].sort((a,b)=>a.index-b.index).map((entry)=>
        Object.freeze({...entry,cells:Object.freeze(entry.cells.sort((a,b)=>a.column-b.column))}))),
      // An AST-only session omits the optional table presentation. The
      // worksheet table above is the binding used for record creation.
      ...(table && item.tables && {tables:Object.freeze(item.tables.map((candidate) =>
        candidate.id === table.id || candidate.name === table.displayName || candidate.name === table.name
          ? expandTable(candidate) : candidate))}),
    });
  });
  const edit:RecordAppendEdit = Object.freeze({kind:'sheet.appendRecordGrid',sheetId:sheet.id,row,expansion,startColumn:range.start.column,
    endColumn:range.end.column,styles:Object.freeze(styles),movedStyles:Object.freeze(Object.fromEntries(moved.flatMap((cell): [string,number][]=>{
      const style = cell.styleIndex ?? sheet.cellPresentations.get(cell.reference)?.effectiveStyleIndex;
      return style === undefined ? [] : [[address(cell.row+1,cell.column),style]];
    }))),
    ...(table ? {tablePart:table.partPath,previousRange:table.range,...optionalField('nextRange', nextRange),
      ...optionalField('filterRange', filterRange)} : {}),
  });
  const changedNodeIds = Object.freeze([...references].map(ref => `xlsx:cell:${sheet.id}:${ref}`));
  return {changes,changedNodeIds,ast:Object.freeze({...ast,meta,workbook:Object.freeze({...ast.workbook,meta}),worksheets,
    gridEdits:Object.freeze([...ast.gridEdits,edit]),
    formulaCacheEdits:Object.freeze(ast.formulaCacheEdits.filter((entry: {sheetId:string;reference:string})=>entry.sheetId!==sheet.id || !references.has(entry.reference))),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...changedNodeIds])]),
    preview:Object.freeze({...ast.preview,workbook:Object.freeze({...workbook,sheets:Object.freeze(projected)})}),
  })};
}
