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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
type PreviewRow = {index:number;cells:import('../spreadsheet/spreadsheetTypes.js').PreviewCell[]};
import type { XlsxWorksheetCellModel, FormulaCacheEdit, XlsxSortStateModel,SpreadsheetDataToolView, SpreadsheetSnapshot, ToolCell } from '../spreadsheet/spreadsheetTypes.js';
import type { RowCompactionEdit } from '../spreadsheet/gridEdits.js';
import type { XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { formatXlsxCellReference, parseXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { trimWorksheetRules } from './validationView.js';
import { planDuplicateRows, type DuplicateRows } from './dataToolsView.js';
import { updateGridShape, updateSharedStringReferences, type RecordTable, } from './gridIndex.js';

// Pending formats are compiled after grid edits. Retained source rows are
// ordered, so an interval of source rows maps to at most one new interval.
// Leave the header, unrelated columns and the styles of cleared tails intact.
type Plan = NonNullable<ReturnType<typeof planRowCompaction>>;
type PendingFormat<F> = {sheetId:string;range:XlsxCellRangeReference;format:F};
function compactFormats<F>(formats: readonly PendingFormat<F>[], {sheet,range,retained,first}: Plan, last: number) {
  if (!formats.length) return formats;
  const result: PendingFormat<F>[]=[];
  const destination=(row: number)=>{
    let low=0,high=retained.length;
    while (low<high) {
      const mid=(low+high)>>>1;
      if (itemAt(retained, mid)<row) low=mid+1; else high=mid;
    }
    return first+low;
  };
  for (const item of formats) {
    const {start,end}=item.range;
    const left=Math.max(start.column,range.start.column),right=Math.min(end.column,range.end.column);
    if (item.sheetId!==sheet.id || right<left || end.row<first || start.row>range.end.row) {
      result.push(item);
      continue;
    }
    const add=(top: number,bottom: number,min=left,max=right)=>{
      if (top>bottom || min>max) return;
      const a=formatXlsxCellReference({row:top,column:min});
      const b=formatXlsxCellReference({row:bottom,column:max});
      result.push(Object.freeze({...item,range:parseXlsxCellRangeReference(a+':'+b)}));
    };
    add(start.row,end.row,start.column,left-1);
    add(start.row,end.row,right+1,end.column);
    add(start.row,first-1);
    add(destination(start.row),destination(end.row+1)-1);
    add(Math.max(last+1,start.row),end.row);
  }
  return Object.freeze(result);
}

// Dropping records preserves their relative order. Contract only complete
// top-to-bottom keys, never a horizontal, alternate or rich sort.
function compactSortState(state: XlsxSortStateModel,bounds: XlsxCellRangeReference,body: number,last: number,newLast: number) {

  const unsupported=()=>{throw Object.assign(new Error('请先清除无法安全缩短的表格排序。'),{code:'XLSX_TABLE_DUPLICATES_SORT'})};
  if(state.columnSort||state.richConditions?.length||!state.conditions?.length)unsupported();
  const shrink=(item: {reference:string;extensionNamespace?:string},key: boolean)=>{
    const area=parseXlsxCellRangeReference(item.reference);
    if(area.end.row!==last||area.start.column<bounds.start.column||area.end.column>bounds.end.column)unsupported();
    if(key ? area.start.row!==body||area.start.column!==area.end.column||item.extensionNamespace
        : ![bounds.start.row,body].includes(area.start.row)||area.start.column!==bounds.start.column||area.end.column!==bounds.end.column)
      unsupported();
    const end=formatXlsxCellReference({...area.end,row:newLast});
    return area.startCell===end?end:area.startCell+':'+end;
  };
  return Object.freeze({...state,reference:shrink(state,false),
    conditions:Object.freeze(state.conditions.map((c)=>Object.freeze({...c,reference:shrink(c,true)})))});
}

export function planRowCompaction(ast: SpreadsheetDataToolView, command: DuplicateRows, options: Parameters<typeof planDuplicateRows>[2] = {}) {
  const plan=planDuplicateRows(ast,command,options);
  const {sheet,duplicates,table,last}=plan;
  if (!duplicates.length) return;
  if (sheet.pages) throw Object.assign(new Error('This XLSX edit requires a fully loaded grid'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
  let {range,first,selected,retained}=plan;
  let resize: {tablePart:string;previousRange:string;nextRange:string;filterRange:string;tableSort?:ReturnType<typeof compactSortState>;filterSort?:ReturnType<typeof compactSortState>} | undefined;
  if(table){
    const bounds=parseXlsxCellRangeReference(table.range);
    // Never move a header, even if it was included for the comparison.
    const body=bounds.start.row+table.headerRowCount;
    if(first>body)throw new Error('删除重复项时不能把第一条记录改作表头。');
    if(first<body){
      // The preview may count the heading as a candidate. It can never
      // serve as the record that wins over data with the same value.
      if(duplicates.some(group=>itemAt(group.rows, 0)<body))
        throw Object.assign(new Error('表头与数据重复，请勾选标题行后重新删除重复项。'),{code:'XLSX_TABLE_DUPLICATES_HEADER'});
      first=body;
      retained=retained.filter(row=>row>=body);
    }
    if(table.filter?.columns?.some(column=>column.criteria))
      throw Object.assign(new Error('请先清除表格中的筛选条件。'),{code:'XLSX_TABLE_DUPLICATES_FILTER'});
    const ref=(row: number)=>{
      const end=formatXlsxCellReference({...bounds.end,row});
      return end===bounds.startCell?end:bounds.startCell+':'+end;
    };
    if(table.filter?.reference && table.filter.reference!==ref(last))throw new Error('筛选范围和表格数据区域不一致。');
    retained=retained.concat(Array.from({length:table.totalsRowCount},(_,i)=>last+1+i));
    const nextEnd=first+retained.length-1;
    if(nextEnd-table.totalsRowCount<body)throw new Error('请保留至少一条表格数据。');
    range=bounds;
    selected=(cell: XlsxCellReference)=>cell.column>=bounds.start.column&&cell.column<=bounds.end.column&&cell.row>=first&&cell.row<=bounds.end.row;
    const newLast=nextEnd-table.totalsRowCount;
    // Structured SUBTOTAL references follow the resized table. Moving a
    // custom A1 total as a plain cell can silently change its start row.
    for(const cell of sheet.cells)if(selected(cell)&&cell.row>last&&cell.formula){
      const text=cell.formula.text;
      if(cell.formulaMembership||cell.formula.kind!=='normal'||translateXlsxFormulaA1References(text,newLast-last,0)!==text)
        throw Object.assign(new Error('请先将合计行中的相对引用改为表格结构化引用。'),{code:'XLSX_TABLE_DUPLICATES_TOTAL'});
    }
    resize={tablePart:table.partPath,previousRange:table.range,nextRange:ref(nextEnd),filterRange:ref(newLast),
      ...(table.sortState&&{tableSort:compactSortState(table.sortState,bounds,body,last,newLast)}),
      ...(table.filter?.sortState&&{filterSort:compactSortState(table.filter.sortState,bounds,body,last,newLast)})};
  }
  const targetOf=new Map(retained.map((row,index)=>[row,first+index]));
  const active=sheet.cells.filter(selected);
  if(table){
    // Hyperlinks and notes are independent objects. Leave them attached
    // to unchanged records, or fail the entire edit before writing anything.
    const moves=(row: number)=>row>=first&&row<=range.end.row&&targetOf.get(row)!==row;
    const affected=duplicates.reduce((row,group)=>Math.min(row,itemAt(group.rows, 1)),Infinity);
    for(const link of sheet.hyperlinks??[]){
      const {start,end}=parseXlsxCellRangeReference(link.reference);
      if(start.column<=range.end.column&&end.column>=range.start.column&&end.row>=affected&&start.row<=range.end.row)
        throw Object.assign(new Error('删除重复项会改变超链接所属的记录。'),{code:'XLSX_TABLE_DUPLICATES_LINK'});
    }
    if(sheet.rows.some((row)=>row.hidden&&moves(row.index)))
      throw Object.assign(new Error('请先显示将被移动或删除的隐藏行。'),{code:'XLSX_TABLE_DUPLICATES_HIDDEN'});
    for(const note of [...(sheet.comments??[]),...(sheet.reviewConversations??[])]){
      if(!note.reference)continue;
      const point=parseXlsxCellReference(note.reference);
      if(selected(point)&&targetOf.get(point.row)!==point.row)
        throw Object.assign(new Error('删除重复项会改变批注所属的记录，请先处理该批注。'),{code:'XLSX_TABLE_DUPLICATES_NOTE'});
    }
  }
  const styles: Record<string,number>={};
  const customRows=new Set(sheet.rows.filter(row=>row.customFormat).map(row=>row.index));
  for (const cell of active) {
    const row=targetOf.get(cell.row);
    if (row===undefined || row===cell.row || cell.styleIndex!==undefined) continue;
    // Preserve a source row's inherited style, including the default when
    // the target would otherwise inherit a different row format.
    const style=sheet.cellPresentations.get(cell.reference)?.effectiveStyleIndex;
    if (style!==undefined || customRows.has(row))
      styles[formatXlsxCellReference({row,column:cell.column})]=style ?? 0;
  }
  const edit:RowCompactionEdit=Object.freeze({kind:'sheet.compactDataRows',sheetId:sheet.id,range:range.reference,first,
    retained:Object.freeze(retained),styles:Object.freeze(styles),...resize});
  return {sheet,range,first,selected,retained,active,targetOf,edit,table};
}

// External contracts rules attached to a table body with the data. Rules
// covering a larger area (e.g. the entire column) are not table-owned.
export function compactTableRules(ast: SpreadsheetDataToolView,edit: Plan['edit'] | undefined) {
  if(!edit?.tablePart)return [];
  const sheet=ast.worksheets.get(edit.sheetId);
  const table=sheet && !sheet.opaqueSource && sheet.tables.find(t=>t.partPath===edit.tablePart);
  if(!sheet||sheet.opaqueSource||!table)throw new Error('Table not found');
  if (!edit.previousRange || !edit.filterRange) throw new Error('Missing XLSX table filter bounds');
  const old=parseXlsxCellRangeReference(edit.previousRange);
  const last=old.end.row-table.totalsRowCount;
  const first=parseXlsxCellRangeReference(edit.filterRange).end.row+1;
  const owned=new Set([...sheet.dataValidations,...sheet.conditionalFormattingRules].filter(rule=>
    rule.ranges.length===1&&rule.ranges.every((ref)=>{
      const area=parseXlsxCellRangeReference(ref);
      return [old.start.row,old.start.row+table.headerRowCount].includes(area.start.row) && area.end.row===last &&
        area.start.column>=old.start.column && area.end.column<=old.end.column;
    })).map(rule=>rule.id));
  if(!owned.size)return [];
  const start=formatXlsxCellReference({...old.start,row:first});
  const end=formatXlsxCellReference({...old.end,row:last});
  const cuts=[parseXlsxCellRangeReference(start+':'+end)];
  return ['validation','conditions'].flatMap(scope=>trimWorksheetRules(sheet,cuts,scope))
    .filter(c=>owned.has('validationId' in c ? c.validationId : c.ruleId));
}

export function deduplicateXlsxRows(ast: SpreadsheetSnapshot, command: DuplicateRows) {
  const plan=planRowCompaction(ast,command,{verified:true});
  if (!plan) return {ast,changed:false as const,validateMaterialization:true};
  const {sheet,range,first,selected,retained,active,targetOf,edit,table}=plan;
  const resized=<T extends RecordTable>(tables: readonly T[])=>!table?tables:Object.freeze(tables.map(t=>{
    if(t.id!==table.id || !edit.nextRange || !edit.filterRange)return t;
    if (!t.filter) return Object.freeze({...t,range:edit.nextRange,...(edit.tableSort&&{sortState:edit.tableSort})});
    const {missingReference,...filter}=t.filter;
    return Object.freeze({...t,range:edit.nextRange,...(edit.tableSort&&{sortState:edit.tableSort}),
      filter:Object.freeze({...filter,reference:edit.filterRange,...(edit.filterSort&&{sortState:edit.filterSort})})});
  }));
  // Grid edits are materialized before pending filter edits. A filter
  // that was set then cleared still carries its pre-compaction reference.
  const filterEdits=table ? Object.freeze(ast.filterEdits.map(pending=>
    edit.filterRange!==undefined&&pending.sheetId===sheet.id&&pending.tableId===table.id
      ? Object.freeze({...pending,reference:edit.filterRange}) : pending)) : ast.filterEdits;
  const last=first+retained.length-1;
  const numberFormatRanges=compactFormats(ast.numberFormatRanges,plan,last);
  const tailFormats=numberFormatRanges.filter(item=>item.sheetId===sheet.id && item.range.end.row>last &&
    item.range.start.row<=range.end.row && item.range.start.column<=range.end.column && item.range.end.column>=range.start.column);
  const format=(cell: ToolCell)=>sheet.cellPresentations.get(cell.reference);
  const cells=sheet.cells.filter((cell)=>!selected(cell));
  const presentations=new Map(sheet.cellPresentations);
  const references=new Set<string>();
  const removed: { previous: XlsxWorksheetCellModel; }[]=[];
  const touchedRows=new Set<number>();
  for (const cell of active) {
    touchedRows.add(cell.row);
    if (!targetOf.has(cell.row) && cell.content?.kind==='sharedString') removed.push({previous:cell});
    references.add(cell.reference);
    presentations.delete(cell.reference);
    if (cell.row<=last || cell.styleIndex===undefined && !tailFormats.some(({range:{start,end}})=>
      cell.row>=start.row && cell.row<=end.row && cell.column>=start.column && cell.column<=end.column)) continue;
    cells.push(Object.freeze({
      id:cell.id,reference:cell.reference,row:cell.row,column:cell.column,...optionalField('styleIndex', cell.styleIndex),storageType:'n',phonetic:false,
    }));
    const presentation=format(cell);
        if (presentation) {
      const {displayValue,temporal,numberFormatEvaluation,...rest}=presentation;
      presentations.set(cell.reference,Object.freeze(rest));
    }
  }
  for (const cell of active) {
    const row=targetOf.get(cell.row);
    if (row===undefined) continue;
    touchedRows.add(row);
    const ref=formatXlsxCellReference({row,column:cell.column});
    const presentation=format(cell);
    if (row===cell.row) cells.push(cell);
    else {
      const styleIndex=cell.styleIndex ?? edit.styles[ref];
      const formula=cell.formula && Object.freeze({...cell.formula,text:translateXlsxFormulaA1References(cell.formula.text,row-cell.row,0)});
      cells.push(Object.freeze({...cell,id:`${sheet.id}:cell:${ref}`, reference:ref,row,
        ...(styleIndex!==undefined ? {styleIndex} : {}),...(formula?{formula}:{})}));
    }
    if (presentation) presentations.set(ref,Object.freeze({...presentation, reference:ref,row}));
    references.add(ref);
  }
  cells.sort((a,b)=>a.row-b.row || a.column-b.column);
  const sharedStrings=updateSharedStringReferences(ast.sharedStrings,removed);
  const shape=updateGridShape(sheet,cells,Array.from(touchedRows,row=>({reference:{row,column:range.start.column}})));
  const meta=createNodeMeta({...ast.meta,dirtyState:'modified'});
  const worksheets=new Map(ast.worksheets);
  worksheets.set(sheet.id,Object.freeze({...sheet,tables:resized(sheet.tables),cells:Object.freeze(cells),cellPresentations:presentations,
    ...(shape && {rows:shape.rows,dimension:shape.dimension}),
    meta:createNodeMeta({...sheet.meta,dirtyState:'modified'})}));
  const preview=ast.preview;
  const allSheets=preview.workbook.sheets.map((item)=>{
    if(item.id!==sheet.id) return item;
    const original=item.rows;
    const rows=new Map<number,PreviewRow>(original.map((row)=>[row.index,{...row,cells:row.cells.filter((cell)=>!selected(cell))}]));
    for(const source of original) {
      const row=targetOf.get(source.index);
      if(row===undefined) continue;
      const target=(rows.get(row) ?? {index:row,cells:[]});
      for(const cell of source.cells) {
        if(!selected(cell)) continue;
        const ref=formatXlsxCellReference({row,column:cell.column});
        const formula=typeof cell.formula==='string' ? translateXlsxFormulaA1References(cell.formula,row-source.index,0) : undefined;
        target.cells.push({...cell,ref,row,...(formula?{formula,formulaBarValue:'='+formula}:{})});
      }
      rows.set(row,target);
    }
    const present=shape && new Set(shape.rows.map(row=>row.index));
    return Object.freeze({...item,...(item.tables && {tables:resized(item.tables)}),...(shape && {maxRow:Math.max(shape.maxRow,shape.rows.at(-1)?.index??0),maxColumn:shape.maxColumn}),
      rows:Object.freeze([...rows.values()].filter((row)=>!present || row.cells.length || present.has(row.index)).sort((a,b)=>a.index-b.index)
      .map((row)=>Object.freeze({...row,cells:Object.freeze(row.cells.sort((a,b)=>a.column-b.column))})))});
  });
  const changedNodeIds=Object.freeze([...references].map(cell=>'xlsx:cell:'+sheet.id+':'+cell)
    .concat(table?['xlsx:table:'+table.id]:[]));
  // Cached results compile after structural edits. If a retained formula
  // recomputes to the same result, no later calculation will enqueue it again.
  const formulaCacheEdits: FormulaCacheEdit[]=[];
  for (const entry of ast.formulaCacheEdits) {
    if (entry.sheetId!==sheet.id || !references.has(entry.reference)) {
      formulaCacheEdits.push(entry);
      continue;
    }
    const point=parseXlsxCellReference(entry.reference);
    const row=targetOf.get(point.row);
    if (row!==undefined) formulaCacheEdits.push(row===point.row ? entry :
      Object.freeze({...entry,reference:formatXlsxCellReference({row,column:point.column})}));
  }
  const changes=Object.freeze([{kind:'property',nodeId:'xlsx:worksheet:'+sheet.id,property:'dataRows',
    before:{range:range.reference,first},after:{retained}},...(table?[Object.freeze({kind:'property',
      nodeId:'xlsx:table:'+table.id,property:'range',before:table.range,...optionalField('after', edit.nextRange)})]:[])]);
  return Object.freeze({ast:Object.freeze({...ast,meta,workbook:Object.freeze({...ast.workbook,meta}),worksheets,
    numberFormatRanges,filterEdits,sharedStrings,...(sharedStrings!==ast.sharedStrings && {sharedStringCountsDirty:true}),
    gridEdits:Object.freeze([...ast.gridEdits,edit]),
    formulaCacheEdits:Object.freeze(formulaCacheEdits),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...changedNodeIds])]),
    preview:Object.freeze({...preview,workbook:Object.freeze({...preview.workbook,sheets:Object.freeze(allSheets)})}),
  }),changed:true,validateMaterialization:true,changedNodeIds,structuralChanges:changes,
    inverse:Object.freeze({kind:'xlsx.internal.restore',commandKind:command.kind})});
}
