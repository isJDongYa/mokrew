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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import type { AxisEdit, BoundWorksheet, PreviewSheet, SpreadsheetSnapshot, XlsxWorksheetCellModel, XlsxWorksheetColumnRangeModel } from '../spreadsheet/spreadsheetTypes.js';
import { assertAvailableSheetName } from '../spreadsheet/workbookEditor.js';
import { rewriteXlsxFormulaSheetReference } from '../spreadsheet/formulaReferences.js';
import { projectGridLinks } from './hyperlinks.js';
import { gridExtent, groupedFormulas } from '../ast/gridIndex.js';
import { markXlsxNodeEdited, freezeXlsxTree } from '../ast/workbookAst.js';
import { projectXlsxMerges } from '../ast/mergedRanges.js';
import { createXlsxReferenceTransform } from '../spreadsheet/referenceTransform.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, MAX_XLSX_ROW, MAX_XLSX_COLUMN } from '../spreadsheet/cellReference.js';

type Sheet = Extract<BoundWorksheet, { opaqueSource?: false; pages?: never }>;
type ColumnNormalizer = (columns: Map<number, XlsxWorksheetColumnRangeModel>) =>
  readonly Omit<XlsxWorksheetColumnRangeModel,'id'>[];
type Transform = Pick<ReturnType<typeof createXlsxReferenceTransform>, 'formula'> & {
  coordinate: (coordinate: number) => number;
  range: (range: string) => ReturnType<typeof parseXlsxCellRangeReference>;
  mutation: {axis?: 'row' | 'column'; start?: number; count?: number};
};
type Rule = {
  id: string; ranges: readonly string[]; formulas?: readonly string[]; formula1?: string; formula2?: string;
};

// Objects with additional reference owners still use the source transaction.
// Never publish a partial move of such a workbook.
function supported(ast: SpreadsheetSnapshot, target: Sheet, axis?: 'row' | 'column') {
  const book = ast.workbook;
  if (book.volatileDependencies || ast.metadataCatalog || ast.sheetOrderDirty || book.calculationChain || book.revisionHistory ||
      book.calculation?.referenceMode === 'R1C1' || book.pivotCaches?.length || book.advancedData?.pivotTables?.length ||
      book.advancedData?.pivotCacheDefinitions?.length || book.externalReferences?.length ||
      book.customWorkbookViews?.length || book.advancedData?.artifacts?.length || book.extensions?.activeContent?.length ||
      ast.rowEdits.length || ast.filterEdits.length || ast.validationEdits.length || ast.conditionalEdits.length ||
      ast.numberFormatRanges.length || ast.dirtyColumnSpans.length ||
      book.definedNames.some(name => name.type !== 'name') ||
      book.sheets.some(sheet => sheet.kind !== 'worksheet')) return false;
  if (target.views.some(view => view.pane || view.selections?.length || view.topLeftCell) ||
      Object.keys(ast.dirtyWorksheetViewFields).length ||
      axis === 'column' && target.rows.some(row =>row.spans?.length)) return false;
  for (const sheet of ast.worksheets.values()) {
    if(sheet.pages && !sheet.pages.formulas)continue;
    if (sheet.pages || sheet.opaqueSource || sheet.autoFilter || sheet.tables.length || sheet.comments.length || sheet.drawings.length ||
        sheet.reviewConversations.length || sheet.cellWatches.length || sheet.ignoredErrors.length ||
        sheet.protectedRanges.length || sheet.customViews.length || sheet.sparklineGroups.length || sheet.extensions.length ||
        sheet.smartTags.length || sheet.rowBreaks || sheet.columnBreaks || groupedFormulas(sheet.cells).length ||
        sheet.dataValidations.some(rule => rule.source !== 'base') ||
        sheet.conditionalFormattingRules.some(rule => rule.type !== 'cellIs' && rule.type !== 'expression')) return false;
  }
  return true;
}

// Reuse a node and its identity whenever the transform has no effect.
function transformList<T>(items: readonly T[], fn: (item: T) => T): readonly T[] {
  let result: T[] | undefined;
  for (const [index,item] of items.entries()) {
    const next = fn(item);
    if (item !== next) {
      result ??= items.slice();
      result[index] = next;
    }
  }
  return result ? Object.freeze(result) : items;
}

function transformRules<T extends Rule>(rules: readonly T[], local: boolean, transform: Transform, rewrite: (text: string) => string) {
  return transformList(rules, rule => {
    const ranges = local ? transformList(rule.ranges, ref=>transform.range(ref).reference) : rule.ranges;
    const formulas = rule.formulas && transformList(rule.formulas,rewrite);
    const formula1 = rule.formula1 && rewrite(rule.formula1);
    const formula2 = rule.formula2 && rewrite(rule.formula2);
    if (ranges === rule.ranges && formulas === rule.formulas && formula1 === rule.formula1 && formula2 === rule.formula2) return rule;
    return Object.freeze({...rule,ranges,...(formulas && {formulas}),
      ...(formula1 !== undefined && {formula1}),...(formula2 !== undefined && {formula2})});
  });
}

function transformGeometry(sheet: Sheet, transform: Transform, cells: readonly XlsxWorksheetCellModel[], normalizeColumns?: ColumnNormalizer) {
  const {axis,start} = transform.mutation;
  if (!axis || start === undefined) throw new Error('Missing XLSX grid transformation');
  const rows = axis !== 'row' ? sheet.rows : transformList(sheet.rows, row => {
    if (row.index < start) return row;
    const index = transform.coordinate(row.index);
    return Object.freeze({...row,id:sheet.id+':row:'+index,index});
  });
  const layout = {...sheet.layout};
  let columnRanges = sheet.columnRanges;
  if (axis === 'row') {
    layout.rows = new Map([...sheet.layout.rows].map(([index,item]) => {
      const row = transform.coordinate(index);
      return [row,index === row ? item : Object.freeze({...item,row})];
    }));
  } else {
    if (!normalizeColumns) throw new Error('Missing XLSX column normalizer');
    const effective = new Map<number, XlsxWorksheetColumnRangeModel>();
    for (const range of columnRanges) {
      for (let i=range.min; i<=range.max; i++) effective.set(transform.coordinate(i),range);
    }
    columnRanges = Object.freeze(normalizeColumns(effective).map((range,index) =>
      Object.freeze({...range,id:sheet.id+':column-range:'+index})));
    layout.columns = new Map<number, XlsxWorksheetColumnRangeModel & { column: number; }>();
    for (const range of columnRanges) {
      for (let column=range.min;column<=range.max;column++) layout.columns.set(column,Object.freeze({...range,column}));
    }
  }
  const mergedRanges = transformList(sheet.mergedRanges,merge => {
    const {reference,startCell,endCell,start,end} = transform.range(merge.reference);
    if (reference === merge.reference) return merge;
    return Object.freeze({...merge,id:sheet.id+':merge:'+reference,reference,startCell,endCell,topLeftCell:startCell,
      rowCount:end.row-start.row+1,columnCount:end.column-start.column+1});
  });
  const cellPresentations = new Map<string, import('../spreadsheet/spreadsheetTypes.js').XlsxCellPresentation>();
  for (const [address,style] of sheet.cellPresentations) cellPresentations.set(transform.range(address).reference,style);
  return {rows,layout:Object.freeze(layout),columnRanges,mergedRanges,cellPresentations,
    dimension:gridExtent(cells,mergedRanges).dimension};
}

function updateSheet(sheet: Sheet, local: boolean, transform: Transform, normalizeColumns?: ColumnNormalizer): Sheet {
  const {axis,start} = transform.mutation;
  const rewrite = (text: string)=>transform.formula(text,{transformUnqualified:local});
  const cells = transformList(sheet.cells, cell => {
    const moved = axis && local && start !== undefined && cell[axis] >= start;
    const text = cell.formula && rewrite(cell.formula.text);
    if (!moved && text === cell.formula?.text) return cell;
    const next = {...cell};
    if (axis && moved) {
      next[axis] = transform.coordinate(cell[axis]);
      next.reference = formatXlsxCellReference(next);
      next.id = sheet.id+':cell:'+next.reference;
    }
    if (cell.formula && text !== undefined && text !== cell.formula.text) next.formula = Object.freeze({...cell.formula,text});
    return Object.freeze(next);
  });
  const hyperlinks = transformList(sheet.hyperlinks,link=>{
    const range = local ? transform.range(link.reference) : link;
    const location = link.kind === 'internal' && link.location ? rewrite(link.location) : link.location;
    const {reference,startCell,endCell} = range;
    if (reference === link.reference && location === link.location) return link;
    return Object.freeze({...link,reference,startCell,endCell,id:sheet.id+':hyperlink:'+reference,
      ...(location !== undefined && {location})});
  });
  const dataValidations = transformRules(sheet.dataValidations,local,transform,rewrite);
  const conditionalFormattingRules = transformRules(sheet.conditionalFormattingRules,local,transform,rewrite);
  const conditionalFormattings = transformRules(sheet.conditionalFormattings,local,transform,rewrite);
  if (!local && sheet.cells === cells && sheet.hyperlinks === hyperlinks && sheet.dataValidations === dataValidations &&
      sheet.conditionalFormattingRules === conditionalFormattingRules) return sheet;
  return Object.freeze({...sheet,cells,hyperlinks,conditionalFormattings,conditionalFormattingRules,dataValidations,
    ...(local && transformGeometry(sheet,transform,cells,normalizeColumns)),meta:markXlsxNodeEdited(sheet.meta)});
}

// Preserve the renderer's style information, taking coordinates and formulas
// from the committed grid. No calculation or binding reads a preview value.
function projectSheet(view: PreviewSheet, sheet: Sheet, local: boolean, transform: Transform): PreviewSheet {
  const {axis} = transform.mutation;
  const byRef = new Map(sheet.cells.map(cell =>[cell.reference,cell]));
  const rows = transformList(view.rows,row => {
    const index = local && axis === 'row' ? transform.coordinate(row.index) : row.index;
    const cells = transformList(row.cells,old => {
      const column = local && axis === 'column' ? transform.coordinate(old.column) : old.column;
      const ref = formatXlsxCellReference({row:index,column});
      const formula = byRef.get(ref)?.formula?.text;
      if (ref === old.ref && formula === old.formula) return old;
      return Object.freeze({...old,ref,row:index,column,...(formula !== undefined && {formula,formulaBarValue:'='+formula})});
    });
    return row.index === index && row.cells === cells ? row : Object.freeze({...row,index,cells});
  });
  const updateRules = <T extends {id: string}>(views: readonly T[] | undefined,rules: readonly Rule[]) => {
    if (!views) return;
    const current = new Map(rules.map(rule=>[rule.id,rule]));
    return transformList(views, view => {
      const rule = current.get(view.id);
      return !rule ? view : Object.freeze({...view,...Object.fromEntries(
        (['ranges','formula1','formula2','formulas'] as const).filter(k=>k in rule).map(k=>[k,rule[k]]))});
    });
  };
  const next = {...view,rows,...optionalField('dataValidations', updateRules(view.dataValidations,sheet.dataValidations)),
    ...optionalField('conditionalFormattingRules', updateRules(view.conditionalFormattingRules,sheet.conditionalFormattingRules))};
  if (local) {
    const {maxRow,maxColumn} = gridExtent(sheet.cells,sheet.mergedRanges);
    next.maxRow = Math.max(maxRow,sheet.rows.at(-1)?.index ?? 0);
    next.maxColumn = maxColumn;
    next.layout = Object.freeze({...view.layout,rows:Object.freeze([...sheet.layout.rows.values()]),columns:sheet.columnRanges});
    next.merges = freezeXlsxTree(projectXlsxMerges([...sheet.mergedRanges]));
  }
  return sheet.hyperlinks.length ? projectGridLinks(next,sheet) : Object.freeze(next);
}

export function insertWorksheetAxis(ast: SpreadsheetSnapshot, command: Exclude<AxisEdit,{kind:'workbook.renameSheet'}>, normalizeColumns: ColumnNormalizer) {
  const {sheetId,count} = command;
  const axis = command.kind === 'sheet.insertRows' ? 'row' : 'column';
  const start = command.kind === 'sheet.insertRows' ? command.beforeRow : command.beforeColumn;
  const target = ast.worksheets.get(sheetId);
  if (!target || target.opaqueSource) throw new Error('XLSX worksheet was not found: '+sheetId);
  if (target.pages || !supported(ast,target,axis)) return undefined;
  const maximum = axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
  const referenceTransform = createXlsxReferenceTransform({mutation:'insert',axis,start,count},{targetSheetName:target.name});
  // Only deletions can remove a referenced row or column.
  const transform: Transform = {
    mutation: referenceTransform.mutation,
    formula: referenceTransform.formula,
    coordinate(value) {
      const result = referenceTransform.coordinate(value);
      if (result === undefined) throw new Error('XLSX insertion lost coordinate ' + value);
      return result;
    },
    range(value) {
      const result = referenceTransform.range(value);
      if (!result) throw new Error('XLSX insertion lost range ' + value);
      return result;
    },
  };
  if (start+count-1 > maximum) throw new RangeError('XLSX '+axis+' mutation exceeds '+maximum);
  const overflow = (n: number)=>n >= start && n+count > maximum;
  if (target.cells.some(cell =>overflow(cell[axis])) || (axis === 'row'
      ? target.rows.some(row =>overflow(row.index)) : target.columnRanges.some(range =>overflow(range.max)))) {
    throw new RangeError('XLSX '+axis+' insertion overflows '+axis+' '+maximum);
  }
  const edit = command.kind === 'sheet.insertRows'
    ? Object.freeze({kind:command.kind,sheetId,count,beforeRow:start})
    : Object.freeze({kind:command.kind,sheetId,count,beforeColumn:start});
  return applyTransform(ast,edit,transform,normalizeColumns);
}

export function renameWorksheet(ast: SpreadsheetSnapshot, command: Extract<AxisEdit,{kind:'workbook.renameSheet'}>) {
  const {sheetId,name}=command;
  const target=ast.worksheets.get(sheetId);
  if (!target || target.opaqueSource || target.pages || !supported(ast,target)) return undefined;
  assertAvailableSheetName({model:ast.workbook},name,sheetId);
  if (name === target.name) return {ast,changed:false};
  return applyTransform(ast,Object.freeze({kind:command.kind,sheetId,name}),{
    mutation:{}, coordinate: value => value, range: parseXlsxCellRangeReference,
    formula:(text: string)=>rewriteXlsxFormulaSheetReference(text,target.name,name),
  });
}

function applyTransform(ast: SpreadsheetSnapshot,edit: AxisEdit,transform: Transform,normalizeColumns?: ColumnNormalizer) {
  const {axis,start,count}=transform.mutation;
  const {sheetId}=edit;
  const name = edit.kind === 'workbook.renameSheet' ? edit.name : undefined;
  const target=ast.worksheets.get(sheetId);
  if (!target) throw new Error('Missing XLSX worksheet ' + sheetId);
  const worksheets = new Map<string, BoundWorksheet>();
  const changedNodeIds: string[] = [];
  for (const [id,sheet] of ast.worksheets) {
    if(sheet.pages && id!==sheetId && !sheet.pages.formulas && !sheet.dataConsolidate) {
      worksheets.set(id,sheet);
      continue;
    }
    if (sheet.opaqueSource || sheet.pages) return undefined;
    let updated = updateSheet(sheet,!!axis && id===sheetId,transform,normalizeColumns);
    if (sheet.dataConsolidate) {
      const refs = transformList(sheet.dataConsolidate.refs,source => {
        if (source.relationshipId!==undefined || source.sheet?.toLowerCase()!==target.name.toLowerCase()) return source;
        if (name) return Object.freeze({...source,sheet:name});
        const ref=source.ref && transform.range(source.ref).reference;
        return ref===source.ref ? source : Object.freeze(omitUndefined({...source,ref}));
      });
      if (refs!==sheet.dataConsolidate.refs) updated=Object.freeze({...updated,
        dataConsolidate:Object.freeze({...sheet.dataConsolidate,refs}),meta:markXlsxNodeEdited(sheet.meta)});
    }
    if (name && id === sheetId) updated = Object.freeze({...updated,name,meta:markXlsxNodeEdited(sheet.meta)});
    worksheets.set(id,updated);
    if (updated !== sheet) changedNodeIds.push(sheet.meta.nodeId);
  }
  const definedNames = transformList(ast.workbook.definedNames,name=>{
    const formula = transform.formula(name.formula,{transformUnqualified:name.scope.kind==='sheet' && name.scope.sheetId===sheetId});
    if (formula === name.formula) return name;
    changedNodeIds.push(name.id);
    return Object.freeze({...name,formula});
  });
  const formulaCacheEdits = transformList(ast.formulaCacheEdits,edit=>!axis || edit.sheetId!==sheetId ? edit :
    Object.freeze({...edit,reference:transform.range(edit.reference).reference}));
  const sheets = transformList(ast.preview.workbook.sheets,view=>{
    const updated = worksheets.get(view.id);
    if (!updated || updated.opaqueSource || updated.pages || updated === ast.worksheets.get(view.id)) return view;
    if (ast.preview.deferred) return name && view.id===sheetId ? Object.freeze({...view,name}) : view;
    return projectSheet(name && view.id === sheetId ? {...view,name} : view,updated,!!axis && view.id===sheetId,transform);
  });
  const meta = markXlsxNodeEdited(ast.meta);
  const descriptors=name ? transformList(ast.workbook.sheets,sheet=>sheet.id===sheetId ? Object.freeze({...sheet,name}) : sheet)
    : ast.workbook.sheets;
  const next: SpreadsheetSnapshot = Object.freeze({...ast,meta,worksheets,workbook:Object.freeze({...ast.workbook,sheets:descriptors,definedNames,meta}),
    preview:Object.freeze({...ast.preview,workbook:Object.freeze({...ast.preview.workbook,sheets})}),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...changedNodeIds])]),
    gridEdits:Object.freeze([...ast.gridEdits,edit]),formulaCacheEdits});
  return Object.freeze({changed:true,ast:next,changedNodeIds:Object.freeze(changedNodeIds),
    structuralChanges:freezeXlsxTree([name ?
      {kind:'property',nodeId:target.meta.nodeId,property:'name',before:target.name,after:name}
      : {kind:'insert',nodeId:target.meta.nodeId,axis,start,count}]),
    inverse:Object.freeze({kind:'xlsx.internal.restore',commandKind:edit.kind})});
}
