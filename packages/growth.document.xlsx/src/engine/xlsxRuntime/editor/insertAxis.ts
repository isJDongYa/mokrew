import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import { assertAvailableSheetName } from '../spreadsheet/workbookEditor.js';
import { rewriteXlsxFormulaSheetReference } from '../spreadsheet/formulaReferences.js';
import { projectGridLinks } from './hyperlinks.js';
import { gridExtent, groupedFormulas } from '../ast/gridIndex.js';
import { markXlsxNodeEdited, freezeXlsxTree } from '../ast/workbookAst.js';
import { projectXlsxMerges } from '../ast/mergedRanges.js';
import { createXlsxReferenceTransform } from '../spreadsheet/referenceTransform.js';
import { formatXlsxCellReference, MAX_XLSX_ROW, MAX_XLSX_COLUMN } from '../spreadsheet/cellReference.js';

// Objects with additional reference owners still use the source transaction.
// Never publish a partial move of such a workbook.
function supported(ast: SpreadsheetSnapshot, target: Record<string, any>, axis?: string) {
  const book = ast.workbook;
  if (book.volatileDependencies || ast.metadataCatalog || ast.sheetOrderDirty || book.calculationChain || book.revisionHistory ||
      book.calculation?.referenceMode === 'R1C1' || book.pivotCaches?.length || book.advancedData?.pivotTables?.length ||
      book.advancedData?.pivotCacheDefinitions?.length || book.externalReferences?.length ||
      book.customWorkbookViews?.length || book.advancedData?.artifacts?.length || book.extensions?.activeContent?.length ||
      ast.rowEdits.length || ast.filterEdits.length || ast.validationEdits.length || ast.conditionalEdits.length ||
      ast.numberFormatRanges.length || ast.dirtyColumnSpans.length ||
      book.definedNames.some((name: Record<string, unknown>) => name.type !== 'name') ||
      book.sheets.some(sheet => sheet.kind !== 'worksheet')) return false;
  if (target.views.some((view: Record<string, any>) => view.pane || view.selections?.length || view.topLeftCell) ||
      Object.keys(ast.dirtyWorksheetViewFields).length ||
      axis === 'column' && target.rows.some((row: Record<string, any>)=>row.spans?.length)) return false;
  for (const sheet of ast.worksheets.values()) {
    if(sheet.pages && sheet!==target && !sheet.pages.formulas)continue;
    if (sheet.opaqueSource || sheet.autoFilter || sheet.tables.length || sheet.comments.length || sheet.drawings.length ||
        sheet.reviewConversations.length || sheet.cellWatches.length || sheet.ignoredErrors.length ||
        sheet.protectedRanges.length || sheet.customViews.length || sheet.sparklineGroups.length || sheet.extensions.length ||
        sheet.smartTags.length || sheet.rowBreaks || sheet.columnBreaks || groupedFormulas(sheet.cells).length ||
        sheet.dataValidations.some((rule: Record<string, unknown>) => rule.source !== 'base') ||
        sheet.conditionalFormattingRules.some((rule: Record<string, any>) => !['cellIs','expression'].includes(rule.type))) return false;
  }
  return true;
}

// Reuse a node and its identity whenever the transform has no effect.
function transformList(items: Record<string, any>, fn: (...args: any[]) => any) {
  let result;
  for (const [index,item] of items.entries()) {
    const next = fn(item);
    if (item !== next) {
      result ??= items.slice();
      result[index] = next;
    }
  }
  return result ? Object.freeze(result) : items;
}

function transformRules(rules: any[], local: string, transform: Record<string, any>, rewrite: (...args: any[]) => any) {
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

function transformGeometry(sheet: Record<string, any>, transform: Record<string, any>, cells: any[], normalizeColumns: (...args: any[]) => any) {
  const {axis,start} = transform.mutation;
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
    const effective = new Map();
    for (const range of columnRanges) {
      for (let i=range.min; i<=range.max; i++) effective.set(transform.coordinate(i),range);
    }
    columnRanges = Object.freeze(normalizeColumns(effective).map((range: Record<string, unknown>,index: number) =>
      Object.freeze({...range,id:sheet.id+':column-range:'+index})));
    layout.columns = new Map();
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
  const cellPresentations = new Map();
  for (const [address,style] of sheet.cellPresentations) cellPresentations.set(transform.range(address).reference,style);
  return {rows,layout:Object.freeze(layout),columnRanges,mergedRanges,cellPresentations,
    dimension:gridExtent(cells,mergedRanges).dimension};
}

function updateSheet(sheet: Record<string, any>, local: string, transform: Record<string, any>, normalizeColumns: (effective: Record<string, any>) => readonly any[]) {
  const {axis,start} = transform.mutation;
  const rewrite = (text: string)=>transform.formula(text,{transformUnqualified:local});
  const cells = transformList(sheet.cells, cell => {
    const moved = local && cell[axis] >= start;
    const text = cell.formula && rewrite(cell.formula.text);
    if (!moved && text === cell.formula?.text) return cell;
    const next = {...cell};
    if (moved) {
      next[axis] = transform.coordinate(cell[axis]);
      next.reference = formatXlsxCellReference(next);
      next.id = sheet.id+':cell:'+next.reference;
    }
    if (text !== cell.formula?.text) next.formula = Object.freeze({...cell.formula,text});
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
function projectSheet(view: Record<string, any>, sheet: Record<string, any>, local: string, transform: Record<string, any>) {
  const {axis} = transform.mutation;
  const byRef = new Map(sheet.cells.map((cell: XlsxWorksheetCellModel)=>[cell.reference,cell]));
  const rows = transformList(view.rows,row => {
    const index = local && axis === 'row' ? transform.coordinate(row.index) : row.index;
    const cells = transformList(row.cells,old => {
      const column = local && axis === 'column' ? transform.coordinate(old.column) : old.column;
      const ref = formatXlsxCellReference({row:index,column});
      const formula = (byRef.get(ref) as Record<string, any>)?.formula?.text;
      if (ref === old.ref && formula === old.formula) return old;
      return Object.freeze({...old,ref,row:index,column,...(formula !== undefined && {formula,formulaBarValue:'='+formula})});
    });
    return row.index === index && row.cells === cells ? row : Object.freeze({...row,index,cells});
  });
  const updateRules = (views: any[],rules: any[]) => {
    const current = new Map(rules.map(rule=>[rule.id,rule]));
    return transformList(views, view => {
      const rule = current.get(view.id);
      return !rule ? view : Object.freeze({...view,...Object.fromEntries(
        ['ranges','formula1','formula2','formulas'].filter(k=>k in rule).map(k=>[k,rule[k]]))});
    });
  };
  const next: Record<string, any> = {...view,rows,dataValidations:updateRules(view.dataValidations,sheet.dataValidations),
    conditionalFormattingRules:updateRules(view.conditionalFormattingRules,sheet.conditionalFormattingRules)};
  if (local) {
    const {maxRow,maxColumn} = gridExtent(sheet.cells,sheet.mergedRanges);
    next.maxRow = Math.max(maxRow,sheet.rows.at(-1)?.index ?? 0);
    next.maxColumn = maxColumn;
    next.layout = Object.freeze({...view.layout,rows:Object.freeze([...sheet.layout.rows.values()]),columns:sheet.columnRanges});
    next.merges = freezeXlsxTree(projectXlsxMerges(sheet.mergedRanges));
  }
  return sheet.hyperlinks.length ? projectGridLinks(next,sheet) : Object.freeze(next);
}

export function insertWorksheetAxis(ast: SpreadsheetSnapshot, command: SpreadsheetEdit, normalizeColumns: (effective: Record<string, any>) => readonly any[]) {
  const {sheetId,count} = command;
  const axis = command.kind === 'sheet.insertRows' ? 'row' : 'column';
  const start = axis === 'row' ? command.beforeRow : command.beforeColumn;
  const target = ast.worksheets.get(sheetId);
  if (!target || target.opaqueSource) throw new Error('XLSX worksheet was not found: '+sheetId);
  if (!supported(ast,target,axis)) return undefined;
  const maximum = axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
  const transform = createXlsxReferenceTransform({mutation:'insert',axis,start,count},{targetSheetName:target.name});
  if (start+count-1 > maximum) throw new RangeError('XLSX '+axis+' mutation exceeds '+maximum);
  const overflow = (n: number)=>n >= start && n+count > maximum;
  if (target.cells.some((cell: any)=>overflow(cell[axis])) || (axis === 'row'
      ? target.rows.some((row: Record<string, any>)=>overflow(row.index)) : target.columnRanges.some((range: Record<string, any>)=>overflow(range.max)))) {
    throw new RangeError('XLSX '+axis+' insertion overflows '+axis+' '+maximum);
  }
  const edit = Object.freeze({kind:command.kind,sheetId,count,[axis==='row'?'beforeRow':'beforeColumn']:start});
  return applyTransform(ast,edit,transform,normalizeColumns);
}

export function renameWorksheet(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const {sheetId,name}=command;
  const target=ast.worksheets.get(sheetId);
  if (!target || target.opaqueSource || !supported(ast,target)) return undefined;
  assertAvailableSheetName({model:ast.workbook},name,sheetId);
  if (name === target.name) return {ast,changed:false};
  return applyTransform(ast,Object.freeze({kind:command.kind,sheetId,name}),{
    mutation:{},
    formula:(text: string)=>rewriteXlsxFormulaSheetReference(text,target.name,name),
  });
}

function applyTransform(ast: SpreadsheetSnapshot,edit: SpreadsheetEdit,transform: Record<string, any>,normalizeColumns?: (effective: Record<string, any>) => readonly any[]) {
  const {axis,start,count}=transform.mutation;
  const {sheetId,name}=edit;
  const target=ast.worksheets.get(sheetId);
  const worksheets = new Map();
  const changedNodeIds = [];
  for (const [id,sheet] of ast.worksheets) {
    if(sheet.pages && id!==sheetId && !sheet.pages.formulas && !sheet.dataConsolidate) {
      worksheets.set(id,sheet);
      continue;
    }
    let updated = updateSheet(sheet,axis && id===sheetId,transform,normalizeColumns!);
    if (sheet.dataConsolidate) {
      const refs = transformList(sheet.dataConsolidate.refs,source => {
        if (source.relationshipId!==undefined || source.sheet?.toLowerCase()!==target.name.toLowerCase()) return source;
        if (name) return Object.freeze({...source,sheet:name});
        const ref=source.ref && transform.range(source.ref).reference;
        return ref===source.ref ? source : Object.freeze({...source,ref});
      });
      if (refs!==sheet.dataConsolidate.refs) updated=Object.freeze({...updated,
        dataConsolidate:Object.freeze({...sheet.dataConsolidate,refs}),meta:markXlsxNodeEdited(sheet.meta)});
    }
    if (name && id === sheetId) updated = Object.freeze({...updated,name,meta:markXlsxNodeEdited(sheet.meta)});
    worksheets.set(id,updated);
    if (updated !== sheet) changedNodeIds.push(sheet.meta.nodeId);
  }
  const definedNames = transformList(ast.workbook.definedNames,name=>{
    const formula = transform.formula(name.formula,{transformUnqualified:name.scope.sheetId===sheetId});
    if (formula === name.formula) return name;
    changedNodeIds.push(name.id);
    return Object.freeze({...name,formula});
  });
  const formulaCacheEdits = transformList(ast.formulaCacheEdits,edit=>!axis || edit.sheetId!==sheetId ? edit :
    Object.freeze({...edit,reference:transform.range(edit.reference).reference}));
  const sheets = transformList(ast.preview.workbook.sheets,view=>{
    const updated = worksheets.get(view.id);
    if (updated === ast.worksheets.get(view.id)) return view;
    if (ast.preview.deferred) return name && view.id===sheetId ? Object.freeze({...view,name}) : view;
    return projectSheet(name && view.id === sheetId ? {...view,name} : view,updated,axis && view.id===sheetId,transform);
  });
  const meta = markXlsxNodeEdited(ast.meta);
  const descriptors=name ? transformList(ast.workbook.sheets,sheet=>sheet.id===sheetId ? Object.freeze({...sheet,name}) : sheet)
    : ast.workbook.sheets;
  const next = Object.freeze({...ast,meta,worksheets,workbook:Object.freeze({...ast.workbook,sheets:descriptors,definedNames,meta}),
    preview:Object.freeze({...ast.preview,workbook:Object.freeze({...ast.preview.workbook,sheets})}),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...changedNodeIds])]),
    gridEdits:Object.freeze([...ast.gridEdits,edit]),formulaCacheEdits});
  return Object.freeze({changed:true,ast:next,changedNodeIds:Object.freeze(changedNodeIds),
    structuralChanges:freezeXlsxTree([name ?
      {kind:'property',nodeId:target.meta.nodeId,property:'name',before:target.name,after:name}
      : {kind:'insert',nodeId:target.meta.nodeId,axis,start,count}]),
    inverse:Object.freeze({kind:'xlsx.internal.restore',commandKind:edit.kind})});
}
