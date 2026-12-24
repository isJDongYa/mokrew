import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxSetConditionalFormattingRuleEdit, XlsxWorksheetCellModel, XlsxFormulaEdit, XlsxCellStorageType, XlsxCellContentModel } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { refuseChainRewrite } from '../spreadsheet/chainPayload.js';
import { refuseOpaqueValue } from '../spreadsheet/opaqueCell.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { hasXlsxSheetSpans } from '../spreadsheet/formulaReferences.js';
import { displayImageBinding } from '../compatibility/displayImages.js';
import { checkDelimitedTarget } from '../ast/delimitedTarget.js';
import { validateCalculationPropertiesEdit } from '../spreadsheet/workbookModel.js';
import { validateXlsxWorksheetViewEdit } from '../spreadsheet/worksheetViewEditor.js';
import { viewCell, worksheetSelection } from '../spreadsheet/worksheetSelection.js';
import { filterPagedRecords, sortPagedRecords } from './pagedData.js';
import { updatePagedWorksheet, independentPages } from '../ast/pagedWorkbook.js';
import { cellAt, cellOffset, rowOffset, inheritGroups, defaultWorksheetRow, rowHasProperties,
  updateGridShape, updateSharedStringReferences } from '../ast/gridIndex.js';
import { formattedXlsxValue } from '../ast/agentView.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { validateFormatEdit, validateColumnEdit, validateRowEdit } from '../spreadsheet/worksheetDimensionEditor.js';
import { insertWorksheetAxis, renameWorksheet } from './insertAxis.js';
import { editWorksheetHyperlink } from './hyperlinks.js';
import { isDeepStrictEqual } from 'node:util';
import { assertXlsxWorkbookAst, freezeXlsxTree, markXlsxNodeEdited } from '../ast/workbookAst.js';
import { planXlsxScalarMetadata } from '../ast/metadataBindings.js';
import { planAutoSum } from '../ast/autoSum.js';
import { fallbackText, previewCellStyle, previewDataType, previewTextDetails } from '../spreadsheet/cellPresentation.js';
import { xlsxIsoDateSerial } from '../spreadsheet/dateSerial.js';
import { canonicalXlsxCellContent, validateXlsxTypedCellContent } from '../spreadsheet/cellContent.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { xlsxStoredFormulaText } from '../spreadsheet/formulaLanguage.js';
import { editXlsxRichString } from '../spreadsheet/richText.js';
import { parseXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';
import { applyXlsxWorkbookPropertiesMutation } from '../ast/workbookProperties.js';
import { editXlsxAstMergedRanges, mergedRangeCoveringCell } from '../ast/mergedRanges.js';
import { planXlsxConditionalFormattingEdit } from '../spreadsheet/conditionalFormattingEditor.js';
import { planTextToColumns } from '../ast/dataToolsView.js';
import { planCategorizedSubtotal, planMultiRangeConsolidation } from '../ast/analysisTools.js';
import { planNativeXlsxPivot, stageXlsxPivotDefinition } from '../ast/pivotTool.js';
import { refreshedFilter } from '../ast/filterRefresh.js';
import { compactTableRules, deduplicateXlsxRows } from '../ast/deduplicateRows.js';
import { planXlsxRecordForm, prepareXlsxRecordAppend, xlsxRecordInputs } from '../ast/recordForm.js';
import { planXlsxDataValidationEdit } from '../spreadsheet/dataValidationEditor.js';
import { planXlsxAutoFit } from '../spreadsheet/layoutMetrics.js';
import { applyXlsxNumberFormatToPreviewCell, xlsxNumberFormatSource } from '../ast/numberFormatView.js';
import {
  editXlsxManualRowVisibility, nextXlsxFilterVisibility, previousTableFilterVisibility, resolveImportedFilterRows, normalizeXlsxAutoFilter, normalizeXlsxFilterColumn, updateXlsxFilterColumn, xlsxFilterRgb, xlsxFilterVisibility,
} from '../ast/worksheetFilters.js';

export function applyXlsxWorkbookAstCommand(ast: SpreadsheetSnapshot, command: SpreadsheetEdit, options: Record<string, any> = {}) {
  assertXlsxWorkbookAst(ast);
  if(ast.paged && ast.worksheets.get(command.sheetId)?.pages && ['sheet.insertRows','sheet.sortRange'].includes(command.kind!) && [...ast.worksheets.values()].some(s=>s.pages?.terminal))
    throw Object.assign(new Error('Structural changes affecting paged summaries require the full grid'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
  if (ast.paged && independentPages(ast) && ['sheet.sortRange','sheet.setAutoFilterColumn'].includes(command.kind!)) {
    const sheet=ast.worksheets.get(command.sheetId);
    if (!sheet) throw new Error('Missing XLSX worksheet');
    const sort=command.kind==='sheet.sortRange';
    if(sort && (sheet.tables?.length || command.tableId!==undefined || command.caseSensitive!==undefined || command.sortMethod!==undefined ||
        command.keys?.some((key: Record<string, unknown>)=>key.sortBy!==undefined&&key.sortBy!=='value'||key.customList!==undefined||
            key.color!==undefined||key.iconSet!==undefined||key.iconId!==undefined||key.differentialFormatId!==undefined)))
      throw Object.assign(new Error('请完整加载工作表后再使用这些排序选项。'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
    const reapply=!sort&&command.criteria?.kind==='reapply';
    if(reapply&&(!sheet.autoFilter?.reference||sheet.autoFilter.reference!==command.reference||
        sheet.autoFilter.columns.length!==1||sheet.autoFilter.columns[0].columnId!==command.columnId))
      throw new Error('需要完整加载筛选区域后重新应用。');
    if(!sort&&['dynamic','top10'].includes(command.criteria?.kind))
      throw Object.assign(new Error('需要完整加载区域后应用排名或动态筛选。'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
    const normalized = sort ? undefined : normalizeXlsxFilterColumn({
      columnId:command.columnId,reference:command.reference,
      criteria:reapply?sheet.autoFilter.columns[0].criteria:command.criteria
    },sheet);
    const edit=normalized ?? command;
    const autoFilter=sort ? sheet.autoFilter : !normalized?.criteria ? undefined : updateXlsxFilterColumn(sheet.autoFilter,normalized,sheet.id);
    if(!sort && !reapply && sheet.autoFilter===autoFilter) return {ast,changed:false,changedNodeIds:[],structuralChanges:[]};
    const pages=sort ? sortPagedRecords(sheet.pages,edit as Parameters<typeof sortPagedRecords>[1],options.signal) : filterPagedRecords(sheet.pages,edit as Parameters<typeof filterPagedRecords>[1],options.signal);
    if(pages===sheet.pages) return {ast,changed:false,changedNodeIds:[],structuralChanges:[]};
    const nodeId=sheet.meta.nodeId;
    return {changed:true,ast:updatePagedWorksheet(ast,{...sheet,autoFilter},pages,[nodeId]),changedNodeIds:[nodeId],
      structuralChanges:[{kind:'property',nodeId,property:sort?'rowOrder':'autoFilter',range:edit.reference??command.range}],
      inverse:{kind:'xlsx.internal.restore',commandKind:command.kind}};
  }
  if (ast.paged && command.kind==='sheet.insertRows' && independentPages(ast)) {
    const sheet=ast.worksheets.get(command.sheetId);
    if (!sheet) throw new Error('Missing XLSX worksheet');
    const pages=sheet.pages.insert(command.beforeRow,command.count);
    const nodeId=sheet.meta.nodeId;
    return {changed:true,ast:updatePagedWorksheet(ast,sheet,pages,[nodeId]),changedNodeIds:[nodeId],
      structuralChanges:[{kind:'insert',nodeId,axis:'row',start:command.beforeRow,count:command.count}],
      inverse:{kind:'xlsx.internal.restore',commandKind:command.kind}};
  }
  if(ast.paged && ast.worksheets.get(command.sheetId ?? command.sheet)?.pages && !['sheet.setCell','sheet.setTypedCell','sheet.setRange','workbook.setCalculation'].includes(command.kind!))
    throw Object.assign(new Error('This XLSX edit requires a fully loaded grid'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
  if (command.kind === 'sheet.setHyperlink' || command.kind === 'sheet.deleteHyperlink') {
    return editWorksheetHyperlink(ast,command);
  }
  if (command.kind === 'workbook.renameSheet') return renameWorksheet(ast,command);
  if (command.kind === 'sheet.insertRows' || command.kind === 'sheet.insertColumns') {
    return insertWorksheetAxis(ast,command,normalizeColumnRanges);
  }
  if (command.kind === 'workbook.moveSheet') return applySheetOrderMutation(ast, command);
  if (command.kind === 'workbook.setProperties') return applyXlsxWorkbookPropertiesMutation(ast, command);
  if (command.kind === 'workbook.setSheetState') return applySheetStateMutation(ast, command);
  if (command.kind === 'workbook.setView') return applyWorkbookViewMutation(ast, command);
  if (command.kind === 'workbook.setCalculation') return applyCalculationMutation(ast, command);
  if (command.kind === 'sheet.setProperties') return applyWorksheetPropertiesMutation(ast, command);
  if (command.kind === 'sheet.setViewState') return applyWorksheetViewMutation(ast, command);
  if (command.kind === 'sheet.setFormatProperties') return applyWorksheetFormatMutation(ast, command);
  // Changing an axis style also changes the effective format and protection
  // of existing cells. Use the same source AST rebinding as a range style edit.
  if ((command.kind === 'sheet.setRowProperties' || command.kind === 'sheet.setColumnProperties')
      && (command.styleIndex !== undefined || command.kind === 'sheet.setRowProperties' && command.customFormat !== undefined)) {
    const index = command.styleIndex;
    if (index != null && (!Number.isSafeInteger(index) || index < 0 || index >= (ast.textResources?.styles.cellFormats.length ?? 1)))
      throw new RangeError('Invalid XLSX axis styleIndex');
    return undefined;
  }
  if (command.kind === 'sheet.setRowProperties') return applyRowPropertiesMutation(ast, command);
  if (command.kind === 'sheet.removeDuplicates') {
    let result: Record<string, any>=deduplicateXlsxRows(ast,command);
    if(!result.changed)return result;
    const edits=compactTableRules(ast,result.ast.gridEdits.at(-1));
    for(const edit of edits){
      const updated=edit.kind==='sheet.deleteConditionalFormattingRule'||edit.kind==='sheet.setConditionalFormattingRule'
        ? applyConditionalFormattingMutation(result.ast,edit,options.allocateObjectIdentity)
        : applyDataValidationMutation(result.ast,edit,options.allocateObjectIdentity);
      if(!updated.changed)continue;
      result=Object.freeze({...result,ast:updated.ast,
        changedNodeIds:Object.freeze([...new Set([...result.changedNodeIds,...updated.changedNodeIds])]),
        structuralChanges:Object.freeze([...result.structuralChanges,...updated.structuralChanges])});
    }
    return result;
  }
  if (command.kind === 'sheet.setConditionalFormattingRule' || command.kind === 'sheet.deleteConditionalFormattingRule') {
    return applyConditionalFormattingMutation(ast, command, options.allocateObjectIdentity);
  }
  if (command.kind === 'sheet.setDataValidation') {
    const {sheetId,source,ranges,type} = command;
    return applyDataValidationMutation(ast, {...command,kind:command.kind,sheetId,source,ranges,type}, options.allocateObjectIdentity);
  }
  if (command.kind === 'sheet.deleteDataValidation') {
    const {sheetId,validationId} = command;
    return applyDataValidationMutation(ast, {...command,kind:command.kind,sheetId,validationId}, options.allocateObjectIdentity);
  }
  if (command.kind === 'sheet.setAutoFilterColumn' ||
      command.kind === 'sheet.setAutoFilter' && !ast.worksheets.get(command.sheetId)?.pages)
    return applyFilterColumnMutation(ast, command);
  if (command.kind === 'sheet.filterRange' && command.hasHeader === true) {
    if (!Array.isArray(command.acceptedValues)) throw new TypeError('XLSX filter acceptedValues must be an array');
    const values = command.acceptedValues.filter(value => value !== null && value !== '').map(String);
    return applyFilterColumnMutation(ast, {
      kind: 'sheet.setAutoFilterColumn', sheetId: command.sheetId, reference: command.range,
      columnId: command.column - 1, criteria: {
        kind: 'values', values, blank: values.length !== command.acceptedValues.length,
      },
    });
  }
  if (command.kind === 'sheet.setColumnProperties') return applyColumnPropertiesMutation(ast, command);
  if (command.kind === 'sheet.autoFitColumns' || command.kind === 'sheet.autoFitRows') {
    return applyGeometryFit(ast, command, options);
  }
  if (command.kind === 'sheet.setRangeStyle' && command.style && 'numberFormat' in Object(command.style)
      && command.additionalRanges === undefined && Object.keys(command.style).length === 1) return applyNumberFormatMutation(ast, command);
  const mergedRanges = editXlsxAstMergedRanges(ast, command, options.mergeReview);
  if (mergedRanges) return mergedRanges;
  let mutations;
  let append;
  let report: any;
  if (command.kind === 'sheet.autoSumSelection') {
    const sheet = ast.worksheets.get(command.sheetId);
    if (!sheet || sheet.opaqueSource) throw new Error('找不到可编辑的工作表');
    mutations = planAutoSum(sheet,command.ranges ?? command.range).map(({cell,formula}) =>
      normalizeMutation(sheet.id,cell,{kind:'blank'},{kind:'normal',text:formula},'sheet.setTypedCell'));
  } else if (command.kind === 'sheet.appendRecord') {
    const form = planXlsxRecordForm(ast,command);
    if (form.blockers.length) throw new Error(form.blockers.join(' · '));
    if (command.destination !== form.destination) throw new Error('The record destination changed. Refresh the data form.');
    mutations = xlsxRecordInputs(form, command.values).map((field: Record<string, any>) =>
      normalizeMutation(form.sheet.id,field.cell,field.content,field.formula,'sheet.setTypedCell'));
    append = prepareXlsxRecordAppend(ast,form);
  } else if (command.kind === 'sheet.createPivotTable') {
    report = planNativeXlsxPivot(ast,command);
    if (report.blockers.length) throw new Error(report.blockers.join(' · '));
    if (report.collisions.length) throw new Error('XLSX pivot destination is occupied: '+report.collisions.slice(0,20).join(', '));
    mutations = report.rows.flatMap((row: Record<string, any>)=>row.fields.map((field: Record<string, any>)=>
      normalizeMutation(report.sheet.id,field.cell,field.content,undefined,'sheet.setTypedCell')));
  } else if (command.kind === 'sheet.categorizedSubtotal' || command.kind === 'sheet.consolidateRanges') {
    const plan = report = command.kind === 'sheet.categorizedSubtotal' ? planCategorizedSubtotal(ast,command,options.formulaEnvironment)
      : planMultiRangeConsolidation(ast,command,options.formulaEnvironment);
    if (plan.blockers.length) throw new Error(plan.blockers.join(' · '));
    if (plan.collisions.length && command.allowOverwrite!==true) {
      throw new Error('XLSX report would overwrite '+plan.collisions.slice(0,20).join(', '));
    }
    mutations = plan.rows.flatMap((row: Record<string, any>)=>row.fields.map((field: Record<string, any>)=>
      normalizeMutation(plan.sheet.id,field.cell,field.content,field.formula,'sheet.setTypedCell')));
  } else if (command.kind === 'sheet.textToColumns') {
    const plan = report = planTextToColumns(ast, command, options.formulaEnvironment);
    checkDelimitedTarget(plan,command as Parameters<typeof checkDelimitedTarget>[1],'split');
    mutations = plan.rows.flatMap(row => row.fields.map(field =>
      normalizeMutation(plan.sheet.id, field.cell, field.content, undefined, 'sheet.setTypedCell')));
  } else mutations = cellMutations(ast, command);
  if (!mutations) return undefined;
  // A formula group uses the source transaction to refresh its range, members, and metadata together.
  const editsFormulaCell = command.kind === 'sheet.setCell' || command.kind === 'sheet.setTypedCell';
  if ((editsFormulaCell || ast.metadataCatalog || command.kind === 'sheet.setRange') && mutations.some((mutation: Record<string, any>) => {
    const sheet = ast.workbook.sheets.find(({ id, name }) => id === mutation.sheet || name === mutation.sheet);
    const target = ast.worksheets.get(sheet?.id!);
    const previous = target && cellAt(target.cells,parseXlsxCellReference(mutation.cell));
    return !!previous?.formulaMembership || [previous?.formula, mutation.formula].some(formula => formula && formula.kind !== 'normal');
  })) return undefined;
  let next = append?.ast ?? ast;
  const results = [];
  // A rectangle contains unique addresses. Validate every cell against the
  // same input snapshot, then merge it once instead of copying the grid N times.
  const batch = (command.kind === 'sheet.setRange' || command.kind === 'sheet.textToColumns' || report?.levels || command.kind==='sheet.consolidateRanges') && !ast.metadataCatalog;
  for (const mutation of mutations) {
    const result = planCellMutation(next, mutation);
    if (!result.changed) continue;
    results.push(result);
    if (!batch) next = commitCellMutations(next,[result]);
  }
  if (batch && results.length) next = commitCellMutations(next,results);
  const structure = report && (report.levels || report.dataConsolidate) && stageAnalysisStructure(next,report);
  if (structure) next=structure.ast;
  const numberFormats = [];
  for (const [ranges,numberFormat] of [[report?.dateRanges,'yyyy-mm-dd'],[report?.textRanges,'@']]) {
    for(const range of ranges ?? []){
      const edit=applyNumberFormatMutation(next,{sheetId:report.sheet.id,range,style:{numberFormat}});
      if(edit?.changed){next=edit.ast;numberFormats.push(edit)}
    }
  }
  if (results.length === 0 && !structure && !numberFormats.length && !report?.definition) return noChange(ast);
  if (!report?.dateRanges && next.workbook.conformance !== 'strict') for (const plan of results) {
    if (plan.content.kind !== 'date') continue;
    const {sheetId,address,reference} = plan;
    const worksheet = next.worksheets.get(sheetId);
    const format = worksheet.cellPresentations.get(address)?.resolvedStyle?.numberFormat?.code;
    if (format && format !== 'General') continue;
    if (next.numberFormatRanges.some((entry: Record<string, any>) => entry.sheetId === sheetId &&
        reference.row >= entry.range.start.row && reference.row <= entry.range.end.row &&
        reference.column >= entry.range.start.column && reference.column <= entry.range.end.column)) continue;
    const numberFormat = (plan.content as Record<string, any>).iso.includes('T') ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd';
    const edit = applyNumberFormatMutation(next, {sheetId,range:address,style:{numberFormat}});
    if (edit?.changed) {
      next = edit.ast;
      numberFormats.push(edit);
    }
  }
  if (report && (!next.metadataCatalog || structure?.dataConsolidate)) {
    const start=next.gridEdits.length-(next.metadataCatalog?0:results.length);
    const write = Object.freeze({kind:'sheet.writeAnalysisCells',sheetId:report.sheet.id,
      writes:Object.freeze(next.gridEdits.slice(start)),...(structure?.dataConsolidate && {dataConsolidate:structure.dataConsolidate})});
    next = Object.freeze({...next,gridEdits:Object.freeze([...next.gridEdits.slice(0,start),write])});
  }
  const pivot = report?.definition ? stageXlsxPivotDefinition(next,report) : undefined;
  if (pivot) next=pivot.ast;
  // Refresh authored value-list filters on scalar edits, using the same
  // visibility rules as the filter command. Preserve manual row hiding.
  const sheetId=results[0]?.sheetId ?? report.sheet.id;
  let sheet=next.worksheets.get(sheetId);
  const source=ast.worksheets.get(sheetId);
  // Classify imported hidden rows against their original values, before the
  // first write can turn a failed criterion into a match or vice versa.
  if(source&&!source.pages&&sheet&&(source.autoFilter||source.tables.some((t: any[])=>t.filter))){
    let prior=xlsxFilterVisibility(source);
    const pending=prior.unattributed.size,excluded=prior.excluded.size;
    if(pending){
      for(const table of [undefined,...source.tables]){
        const filter: import('../spreadsheet/spreadsheetTypes.js').XlsxAutoFilterModel | undefined=table?table.filter:source.autoFilter;
        if(!filter?.reference)continue;
        const range=parseXlsxCellRangeReference(filter.reference);
        const keys=new Set(filter.columns.filter(c=>c.criteria).map(c=>range.start.column+c.columnId));
        const touched=new Set(results.filter(({reference:r})=>prior.unattributed.has(r.row)&&
          r.row>range.start.row&&r.row<=range.end.row&&keys.has(r.column)).map(p=>p.reference.row));
        if(touched.size)prior=previousTableFilterVisibility({...source,filterVisibility:prior},table,
          ast.sharedStrings,ast.conditionalStyles,xlsxCalendarSystem(ast.workbook),true,touched,ast);
      }
      if(prior.unattributed.size!==pending||prior.excluded.size!==excluded){
        const worksheets=new Map(next.worksheets);
        sheet=Object.freeze({...sheet,filterVisibility:prior,filterVisibilityDirty:true});
        worksheets.set(sheetId,sheet);
        next=Object.freeze({...next,worksheets});
      }
    }
  }
  let visibility;
  if (!sheet?.pages && sheet?.autoFilter?.reference && sheet.autoFilter.columns.some((c: Record<string, any>)=>c.criteria?.kind==='values')) {
    const area=parseXlsxCellRangeReference(sheet.autoFilter.reference);
    const keys=new Set(sheet.autoFilter.columns.filter((c: Record<string, any>)=>c.criteria?.kind==='values').map((c: Record<string, any>)=>area.start.column+c.columnId));
    if(results.some(p=>!p.nextSemantic?.formula && p.reference.row>area.start.row &&
        p.reference.row<=area.end.row && keys.has(p.reference.column))) {
      visibility=applyFilterColumnMutation(next,{sheetId,kind:command.kind},true);
      if(visibility.changed)next=visibility.ast;
    }
  }
  return Object.freeze({
    ast: next,
    changed: true,
    // Deleting cell contents leaves the validation rule in place. Empty
    // strings and formulas are still inputs, even when their result is blank.
    validationTargets: mutations.map(({sheet,cell,materializeKind,value,formula}: Record<string, any>) => ({
      sheet,cell,clear:materializeKind==='sheet.setCell' && value===null && formula===undefined,
    })),
    validateMaterialization: true,
    changedNodeIds: Object.freeze([...new Set([...(structure?.nodeIds ?? []), ...numberFormats.flatMap(edit=>edit.changedNodeIds), ...(append?.changedNodeIds ?? []), ...(visibility?.changedNodeIds ?? []), ...(pivot ? [pivot.table.id] : []), ...results.flatMap(({ changedNodeIds }) => changedNodeIds)])]),
    structuralChanges: Object.freeze([...(structure?.changes ?? []), ...numberFormats.flatMap(edit=>edit.structuralChanges), ...(append?.changes ?? []), ...(visibility?.structuralChanges ?? []), ...(pivot ? [{kind:'insert',nodeId:pivot.table.id,after:pivot.table}] : []), ...results.flatMap(({ structuralChanges }) => structuralChanges)]),
    inverse: Object.freeze(numberFormats.length || append || pivot || visibility?.changed || structure ? {kind:'xlsx.internal.restore',commandKind:command.kind} : {
      kind: 'document.batch',
      commands: Object.freeze(results.map(({ inverse }) => inverse).reverse()),
    }),
  });
}

// The report, its native outline and the last consolidation settings belong to
// one revision. Merge row edits once and retain unrelated row properties.
function stageAnalysisStructure(ast: SpreadsheetSnapshot, report: Record<string, any>) {
  const sheetId=report.sheet.id;
  const sheet=ast.worksheets.get(sheetId);
  const changes=[];
  const patch: Record<string, any>={};
  let rowEdits=ast.rowEdits;
  if (report.levels) {
    const edits=new Map(rowEdits.map((edit: SpreadsheetEdit)=>[edit.sheetId+'\0'+edit.row,edit]));
    const rows=sheet.rows.map((row: Record<string, any>)=>{
      const level=report.levels.get(row.index);
      if (level===undefined || level===(row.outlineLevel??0)) return row;
      const key=sheetId+'\0'+row.index;
      edits.set(key,Object.freeze({...(edits.get(key) as Record<string, any>),kind:'sheet.setRowProperties',sheetId,row:row.index,outlineLevel:level}));
      changes.push(Object.freeze({kind:'property',nodeId:'xlsx:row:'+sheetId+':'+row.index,
        property:'outlineLevel',before:row.outlineLevel??0,after:level}));
      return Object.freeze({...row,outlineLevel:level});
    });
    if (changes.length) {
      patch.rows=Object.freeze(rows);
      patch.format=worksheetFormatWithOutlineCaches(sheet,rows,sheet.columnRanges);
      rowEdits=Object.freeze([...edits.values()]);
    }
  }
  if (report.dataConsolidate && !isDeepStrictEqual(sheet.dataConsolidate,report.dataConsolidate)) {
    patch.dataConsolidate=report.dataConsolidate;
    changes.push(Object.freeze({kind:'property',nodeId:'xlsx:worksheet:'+sheetId,property:'dataConsolidate',
      before:sheet.dataConsolidate,after:report.dataConsolidate}));
  }
  if (!changes.length) return;
  const nodeIds=changes.map(change=>change.nodeId);
  const meta=markXlsxNodeEdited(ast.meta);
  const worksheets=new Map(ast.worksheets);
  worksheets.set(sheetId,Object.freeze({...sheet,...patch,meta:markXlsxNodeEdited(sheet.meta)}));
  return {changes,nodeIds,dataConsolidate:patch.dataConsolidate,ast:Object.freeze({...ast,meta,worksheets,rowEdits,
    workbook:Object.freeze({...ast.workbook,meta}),dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...nodeIds])])})};
}

function applyConditionalFormattingMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit, allocateObjectIdentity: any) {
  const sheet = ast.worksheets.get(command.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${command.sheetId}`);
  const { format, ...raw } = command;
  const patch = conditionalStyle(format);
  const sourceId = sheet.conditionalFormattingRules.find((rule: Record<string, unknown>) => rule.id === raw.ruleId)?.dxfId;
  const previous = sourceId === undefined ? undefined : ast.conditionalStyles[sourceId];
  const style = patch && freezeXlsxTree({ ...previous, ...patch,
    ...(patch.font ? { font: { ...previous?.font, ...patch.font } } : {}),
  });
  const styles = style ? Object.freeze([...ast.conditionalStyles, style]) : ast.conditionalStyles;
  const edit = freezeXlsxTree(structuredClone(style ? { ...raw, dxfId: styles.length - 1 } : raw));
  const { rules, formattings, uid } = planXlsxConditionalFormattingEdit(sheet, edit as XlsxSetConditionalFormattingRuleEdit, allocateObjectIdentity);
  const conditionalFormattingRules = rules.map(rule => {
    if (rule.dxfId === undefined) return rule;
    const differentialStyle = styles[rule.dxfId];
    if (!differentialStyle) throw new RangeError('XLSX conditional formatting style index is invalid');
    return Object.freeze({ ...rule, differentialStyle });
  });
  if (!style && JSON.stringify(conditionalFormattingRules) === JSON.stringify(sheet.conditionalFormattingRules)) {
    return Object.freeze({ ...noChange(ast), validateMaterialization: true });
  }
  const meta = markXlsxNodeEdited(ast.meta);
  const worksheets = new Map(ast.worksheets);
  const nodeId = `xlsx:conditional-formats:${sheet.id}`;
  worksheets.set(sheet.id, Object.freeze({ ...sheet, meta: markXlsxNodeEdited(sheet.meta), conditionalFormattings: formattings,
    conditionalFormattingRules: Object.freeze(conditionalFormattingRules) }));
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta, workbook: Object.freeze({ ...ast.workbook, meta }), worksheets,
      conditionalStyles: styles, conditionalEdits: Object.freeze([...ast.conditionalEdits, Object.freeze({ edit, uid })]),
      ...(patch ? { differentialStyleEdits: Object.freeze([...ast.differentialStyleEdits,
        Object.freeze({ index: styles.length - 1, style: Object.freeze({ ...patch, sourceId }) })]) } : {}),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true, validateMaterialization: true, changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId, property: 'conditionalFormattingRules', before: sheet.conditionalFormattingRules, after: conditionalFormattingRules,
    })]),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
}

function conditionalStyle(input: Record<string, any>) {
  if (input === undefined) return undefined;
  const fontToggles = ['bold', 'italic', 'strike'];
  if (!input || typeof input !== 'object' || Array.isArray(input)
      || fontToggles.some(key => input[key] !== undefined && typeof input[key] !== 'boolean')) {
    throw new TypeError('XLSX conditional formatting style is invalid');
  }
  function color(value: string) {
    if (value === undefined) return undefined;
    if (typeof value !== 'string' || !/^#[0-9a-f]{6}$/iu.test(value)) throw new TypeError('XLSX conditional colors must use #RRGGBB');
    return { kind: 'rgb', rgb: ('FF' + value.slice(1)).toUpperCase() };
  }
  const fill = color(input.fill);
  const fontColor = color(input.color);
  const underline = input.underline;
  if (underline !== undefined && !['none', 'single', 'double'].includes(underline)) throw new RangeError('Invalid XLSX conditional underline');
  const font = Object.fromEntries(fontToggles.filter(key => input[key] !== undefined).map(key => [key, input[key]]));
  if (fontColor) font.color = fontColor;
  if (underline !== undefined) font.underline = underline;
  if (!fill && !Object.keys(font).length) throw new TypeError('XLSX conditional formatting style is empty');
  return freezeXlsxTree({
    ...(fill ? { fill: { kind: 'pattern', pattern: 'solid', background: fill } } : {}),
    ...(Object.keys(font).length ? { font } : {}),
  });
}

function applyDataValidationMutation(ast: SpreadsheetSnapshot, command: Parameters<typeof planXlsxDataValidationEdit>[1], allocateObjectIdentity: Parameters<typeof planXlsxDataValidationEdit>[2]) {
  const sheet = ast.worksheets.get(command.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${command.sheetId}`);
  const { validations, collections, existing, rule, uid, edit = command } = planXlsxDataValidationEdit(sheet, command, allocateObjectIdentity);
  if (JSON.stringify(validations) === JSON.stringify(sheet.dataValidations)
      && JSON.stringify(collections) === JSON.stringify(sheet.dataValidationCollections)) {
    return Object.freeze({ ...noChange(ast), validateMaterialization: true });
  }
  const target = rule ?? existing;
  if (!target) throw new Error('XLSX validation edit needs an existing or replacement rule');
  const nodeId = `xlsx:validation:${target.id}`;
  const meta = markXlsxNodeEdited(ast.meta);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(sheet.id, Object.freeze({ ...sheet, meta: markXlsxNodeEdited(sheet.meta),
    dataValidations: validations, dataValidationCollections: collections }));
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta, workbook: Object.freeze({ ...ast.workbook, meta }), worksheets,
      validationEdits: Object.freeze([...ast.validationEdits, Object.freeze({ edit: freezeXlsxTree(structuredClone(edit)), uid })]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true, validateMaterialization: true, changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: rule ? existing ? 'replace' : 'insert' : 'delete', nodeId, before: existing, after: rule,
    })]),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
}

// Auto-fit is an edit on the active revision. Preview rows may be absent,
// stale, or limited to a window. Stream only the requested AST cells after
// the layout planner has validated its range and measurement budget.
function* geometryRows(ast: SpreadsheetSnapshot, sheet: Record<string, any>, command: SpreadsheetEdit, column: boolean) {
  let row;
  const styles = new Map();
  for (const cell of sheet.cells) {
    const index = column ? cell.column : cell.row;
    if (index < command.min || index > command.max) continue;
    if (cell.row !== row?.index) {
      if (row) yield row;
      const props = sheet.rows[rowOffset(sheet.rows,cell.row)];
      const styleIndex = props?.index === cell.row && props.customFormat ? props.styleIndex : undefined;
      row = {index:cell.row, styleIndex, cells:[]};
    }
    const rich = cell.metadata?.richValue;
    if (!rich && !cell.content) continue;
    const inherited = cell.styleIndex ?? row!.styleIndex ??
      sheet.columnRanges.findLast((span: Record<string, any>) => span.min <= cell.column && span.max >= cell.column)?.styleIndex ?? 0;
    if (!styles.has(inherited)) {
      const bound = sheet.cellPresentations.get(cell.reference);
      const resolved = bound?.effectiveStyleIndex === inherited && bound.resolvedStyle ||
        resolveXlsxStyle(ast.textResources?.styles, ast.textResources?.theme, inherited);
      styles.set(inherited, previewCellStyle(resolved));
    }
    const style = styles.get(inherited);
    const value = (rich && (rich.displayText ?? fallbackText(rich))) ??
      formattedXlsxValue(ast, sheet as Parameters<typeof formattedXlsxValue>[1], cell, undefined, style.numberFormat);
    (row!.cells as Record<string, any>[]).push({ row:cell.row, column:cell.column, value, style,
      ...previewTextDetails(cell,ast.sharedStrings,sheet.phoneticProperties,ast.textResources) });
  }
  if (row) yield row;
}

function applyGeometryFit(ast: SpreadsheetSnapshot, command: SpreadsheetEdit, options: Record<string, any>) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet || worksheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${command.sheetId}`);
  const column = command.kind === 'sheet.autoFitColumns';
  const rows = geometryRows(ast, worksheet, command, column);
  // When desktop and paper use different font substitutions, fit both.
  // Keep the command in workbook character units, never in screen pixels.
  const ruler = options.layoutMetrics?.gridRuler?.(worksheet.layout?.normalFont);
  const digitWidth = ruler ? Math.min(ast.columnDigitWidth, ruler.digitWidth / ruler.scale) : ast.columnDigitWidth;
  const plan = planXlsxAutoFit(worksheet, rows, command, column ? 'column' : 'row', digitWidth, options);
  let next = ast;
  const results = [];
  for (const edit of plan) {
    const result = column ? applyColumnPropertiesMutation(next, edit) : applyRowPropertiesMutation(next, edit);
    if (result.changed) results.push(result);
    next = result.ast;
  }
  if (!results.length) return noChange(ast);
  return Object.freeze({
    ast: next, changed: true,
    changedNodeIds: Object.freeze(results.flatMap(result => result.changedNodeIds)),
    structuralChanges: Object.freeze(results.flatMap(result => result.structuralChanges as readonly Record<string, any>[])),
    inverse: Object.freeze({ kind: 'document.batch', commands: Object.freeze(results.map(result => result.inverse).reverse()) }),
  });
}

function applyNumberFormatMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet || worksheet.opaqueSource) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  const range = parseXlsxCellRangeReference(command.range);
  if (typeof command.style.numberFormat !== 'string' || !command.style.numberFormat.trim()) {
    throw new TypeError('XLSX number format is empty');
  }
  const size=(range.end.row-range.start.row+1)*(range.end.column-range.start.column+1);
  if(size>1_000_000)throw new RangeError('XLSX range style edit exceeds 1000000 cells');
  // The range overlay can format existing cells. Creating physical blank
  // cells and their style references requires the typed source transaction.
  let present=0;
  for(let i=cellOffset(worksheet.cells,range.start); i<worksheet.cells.length; i++){
    const cell=worksheet.cells[i];
    if(cell.row>range.end.row)break;
    if(cell.column>=range.start.column && cell.column<=range.end.column)present++;
  }
  if(present!==size)return undefined;
  const format = parseXlsxNumberFormat(command.style.numberFormat);
  const latest = ast.numberFormatRanges.at(-1);
  if (latest?.sheetId === worksheet.id && latest.range.reference === range.reference &&
      latest.format.source === format.source) return noChange(ast);
  const meta = markXlsxNodeEdited(ast.meta);
  const nodeId = `xlsx:range-format:${worksheet.id}:${range.reference}`;
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta,
      workbook: Object.freeze({ ...ast.workbook, meta }),
      numberFormatRanges: Object.freeze([...ast.numberFormatRanges, Object.freeze({ sheetId: worksheet.id, range, format })]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property: 'numberFormat', after: format.source })]),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
}

const WORKSHEET_PROPERTY_FIELDS = Object.freeze([
  'syncHorizontal', 'syncVertical', 'syncReference', 'transitionEvaluation', 'transitionEntry',
  'published', 'codeName', 'filterMode', 'enableFormatConditionsCalculation', 'fitToPage', 'autoPageBreaks', 'summaryBelow',
]);

function applyWorksheetPropertiesMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  validateWorksheetPropertiesMutation(command);
  const properties = { ...(worksheet.properties ?? {}) };
  const changedFields = [];
  for (const field of WORKSHEET_PROPERTY_FIELDS) {
    if (command[field] === undefined) continue;
    const value = field === 'syncReference' && command[field] !== null
      ? parseXlsxCellRangeReference(command[field]).reference
      : command[field];
    if (value === null) delete properties[field];
    else properties[field] = value;
    if (properties[field] !== worksheet.properties?.[field]) changedFields.push(field);
  }
  if (changedFields.length === 0) return noChange(ast);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(command.sheetId, Object.freeze({
    ...worksheet,
    properties: freezeXlsxTree(properties),
    meta: markXlsxNodeEdited(worksheet.meta),
  }));
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const nodeId = `xlsx:worksheet:${command.sheetId}`;
  const inverse = { kind: 'sheet.setProperties' as const, sheetId: command.sheetId };
  for (const field of changedFields) inverse[field as keyof typeof inverse] = worksheet.properties?.[field] ?? null;
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      dirtyWorksheetPropertyFields: Object.freeze({
        ...ast.dirtyWorksheetPropertyFields,
        [command.sheetId]: Object.freeze([...new Set([
          ...(ast.dirtyWorksheetPropertyFields[command.sheetId] ?? []), ...changedFields,
        ])]),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(changedFields.map((property) => Object.freeze({
      kind: 'property', nodeId, property,
      before: worksheet.properties?.[property], after: properties[property],
    }))),
    inverse: Object.freeze(inverse),
  });
}

function validateWorksheetPropertiesMutation(command: SpreadsheetEdit) {
  for (const field of WORKSHEET_PROPERTY_FIELDS.filter((name) => !['syncReference', 'codeName'].includes(name))) {
    if (command[field] !== undefined && command[field] !== null && typeof command[field] !== 'boolean') {
      throw new TypeError(`XLSX worksheet ${field} must be a boolean or null`);
    }
  }
  for (const field of ['syncReference', 'codeName']) {
    if (command[field] !== undefined && command[field] !== null && typeof command[field] !== 'string') {
      throw new TypeError(`XLSX worksheet ${field} must be a string or null`);
    }
  }
}

const WORKSHEET_VIEW_FIELDS = Object.freeze([
  'windowProtection', 'showFormulas', 'showGridLines', 'showRowColumnHeaders', 'showZeros',
  'rightToLeft', 'tabSelected', 'showRuler', 'showOutlineSymbols', 'defaultGridColor',
  'showWhiteSpace', 'showDataTypeIcons', 'view', 'topLeftCell', 'colorId', 'zoomScale',
  'zoomScaleNormal', 'zoomScaleSheetLayoutView', 'zoomScalePageLayoutView', 'pane', 'selections',
]);
const NULLABLE_WORKSHEET_VIEW_FIELDS = new Set([
  'topLeftCell', 'colorId', 'zoomScale', 'zoomScaleNormal', 'zoomScaleSheetLayoutView',
  'zoomScalePageLayoutView', 'pane',
]);

function applyWorksheetViewMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  if (!Number.isSafeInteger(command.workbookViewId) || command.workbookViewId < 0
    || command.workbookViewId >= Math.max(1, ast.workbook.views.length)) {
    throw new TypeError(`XLSX workbookViewId is invalid: ${command.workbookViewId}`);
  }
  const viewIndex = worksheet.views.findIndex(({ workbookViewId }: Record<string, any>) => workbookViewId === command.workbookViewId);
  if (viewIndex < 0) return undefined;
  validateXlsxWorksheetViewEdit(command as Parameters<typeof validateXlsxWorksheetViewEdit>[0]);
  const previous = worksheet.views[viewIndex];
  const nextView = { ...previous };
  const changedFields = [];
  for (const field of WORKSHEET_VIEW_FIELDS) {
    if (command[field] === undefined) continue;
    const value = normalizeWorksheetViewValue(field, command[field], previous[field]);
    if (value === undefined && NULLABLE_WORKSHEET_VIEW_FIELDS.has(field)) delete nextView[field];
    else nextView[field] = value;
    if (JSON.stringify(nextView[field]) !== JSON.stringify(previous[field])) changedFields.push(field);
  }
  if (changedFields.length === 0) return noChange(ast);
  const views = [...worksheet.views];
  views[viewIndex] = freezeXlsxTree(nextView);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(command.sheetId, Object.freeze({
    ...worksheet, views: Object.freeze(views), meta: markXlsxNodeEdited(worksheet.meta),
  }));
  const key = `${command.sheetId}\0${command.workbookViewId}`;
  const previousDirty = ast.dirtyWorksheetViewFields[key];
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const nodeId = `xlsx:worksheet-view:${command.sheetId}:${command.workbookViewId}`;
  const inverse = { kind: 'sheet.setViewState' as const, sheetId: command.sheetId, workbookViewId: command.workbookViewId };
  for (const field of changedFields) {
    inverse[field as keyof typeof inverse] = previous[field] === undefined && NULLABLE_WORKSHEET_VIEW_FIELDS.has(field)
      ? null
      : structuredClone(previous[field]);
  }
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      dirtyWorksheetViewFields: Object.freeze({
        ...ast.dirtyWorksheetViewFields,
        [key]: Object.freeze({
          sheetId: command.sheetId,
          workbookViewId: command.workbookViewId,
          fields: Object.freeze([...new Set([...(previousDirty?.fields ?? []), ...changedFields])]),
        }),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(changedFields.map((property) => Object.freeze({
      kind: 'property', nodeId, property, before: previous[property], after: nextView[property],
    }))),
    inverse: Object.freeze(inverse),
  });
}

function normalizeWorksheetViewValue(field: string, value: any, previous: Record<string, unknown>) {
  if (value === null) return undefined;
  if (field === 'topLeftCell') return viewCell(value);
  if (field === 'pane') {
    const pane: Record<string, any> = { ...(previous ?? {}), ...structuredClone(value) };
    if (pane.topLeftCell !== undefined) pane.topLeftCell = viewCell(pane.topLeftCell);
    pane.activePane ??= 'topLeft';
    pane.state ??= 'split';
    return freezeXlsxTree(pane);
  }
  if (field === 'selections') return Object.freeze(value.map((selection: Record<string, unknown>) => worksheetSelection(selection)));
  return structuredClone(value);
}

const WORKSHEET_FORMAT_FIELDS = Object.freeze([
  'baseColumnWidth', 'defaultColumnWidth', 'defaultRowHeight', 'customHeight', 'zeroHeight',
  'thickTop', 'thickBottom', 'dyDescent',
]);

function applyWorksheetFormatMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  validateFormatEdit(command as Parameters<typeof validateFormatEdit>[0]);
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  const touched = WORKSHEET_FORMAT_FIELDS.filter((field) => command[field] !== undefined);
  if (touched.length === 0) return noChange(ast);
  if (touched.some((field) => command[field] === null)) return undefined;
  const previous = worksheet.format ?? worksheetFormatWithOutlineCaches(worksheet, worksheet.rows, worksheet.columnRanges);
  const format = { ...previous };
  for (const field of touched) format[field] = command[field];
  if (format.dyDescent !== undefined) {
    format.declaredCustomHeight = command.customHeight ?? previous.declaredCustomHeight ?? previous.customHeight;
    format.customHeight = true;
  }
  if (JSON.stringify(previous) === JSON.stringify(format)) return noChange(ast);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(command.sheetId, Object.freeze({
    ...worksheet, format: freezeXlsxTree(format), meta: markXlsxNodeEdited(worksheet.meta),
  }));
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const nodeId = `xlsx:worksheet-format:${command.sheetId}`;
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      dirtyWorksheetFormatFields: Object.freeze({
        ...ast.dirtyWorksheetFormatFields,
        [command.sheetId]: Object.freeze([...new Set([
          ...(ast.dirtyWorksheetFormatFields[command.sheetId] ?? []), ...touched,
        ])]),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(touched.map((property) => Object.freeze({
      kind: 'property', nodeId, property, before: previous[property], after: format[property],
    }))),
    inverse: Object.freeze({
      kind: 'sheet.setFormatProperties', sheetId: command.sheetId,
      ...Object.fromEntries(touched.map((field) => [field, field === 'customHeight' ? previous.declaredCustomHeight ?? previous.customHeight : previous[field] ?? null])),
    }),
  });
}

function applySheetOrderMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const previousPosition = ast.workbook.sheets.findIndex(({ id }) => id === command.sheetId);
  if (previousPosition < 0) throw new Error(`XLSX sheet was not found: ${command.sheetId}`);
  if (!Number.isSafeInteger(command.position) || command.position < 0
    || command.position >= ast.workbook.sheets.length) {
    throw new TypeError(`XLSX sheet position must be between 0 and ${ast.workbook.sheets.length - 1}: ${command.position}`);
  }
  if (previousPosition === command.position) return noChange(ast);
  if (hasXlsxSheetSpans(ast)) return undefined;
  const sheets = [...ast.workbook.sheets];
  const [moved] = sheets.splice(previousPosition, 1);
  sheets.splice(command.position, 0, moved!);
  const positionedSheets = Object.freeze(sheets.map((sheet, position) => Object.freeze({ ...sheet, position })));
  const views = Object.freeze(ast.workbook.views.map((view: Record<string, any>) => Object.freeze({
    ...view,
    firstSheet: movedSheetIndex(view.firstSheet, previousPosition, command.position),
    activeSheet: movedSheetIndex(view.activeSheet, previousPosition, command.position),
  })));
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const nodeId = 'xlsx:workbook:sheets';
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({
        ...ast.workbook, sheets: positionedSheets, views, meta: rootMeta,
        customWorkbookViews: Object.freeze(ast.workbook.customWorkbookViews.map((view: Record<string, any>) => Object.freeze({
          ...view, activeSheet: movedSheetIndex(view.activeSheet, previousPosition, command.position),
        }))),
      }),
      sheetOrderDirty: true,
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'move', nodeId: `xlsx:sheet:${command.sheetId}`,
      before: previousPosition, after: command.position,
    })]),
    inverse: Object.freeze({
      kind: 'workbook.moveSheet', sheetId: command.sheetId, position: previousPosition,
    }),
  });
}

function movedSheetIndex(value: number, from: number, to: number) {
  if (value === from) return to;
  if (from < to && value > from && value <= to) return value - 1;
  if (to < from && value >= to && value < from) return value + 1;
  return value;
}

const CALCULATION_FIELDS = Object.freeze([
  'calculationId', 'mode', 'referenceMode', 'fullCalculationOnLoad', 'iterate',
  'iterationCount', 'iterationDelta', 'fullPrecision', 'calculationCompleted',
  'calculateOnSave', 'concurrentCalculation', 'concurrentManualCount', 'forceFullCalculation',
]);
const NULLABLE_CALCULATION_FIELDS = new Set(['calculationId', 'concurrentManualCount']);

function applyCalculationMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  validateCalculationPropertiesEdit(command);
  const touched = CALCULATION_FIELDS.filter((field) => command[field] !== undefined);
  if (touched.length === 0) return noChange(ast);
  const previous = ast.workbook.calculation;
  const calculation = { ...previous };
  const changedFields = [];
  for (const field of touched) {
    if (command[field] === null && NULLABLE_CALCULATION_FIELDS.has(field)) delete calculation[field];
    else calculation[field] = command[field];
    if (calculation[field] !== previous[field]) changedFields.push(field);
  }
  if (changedFields.length === 0) return noChange(ast);
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const nodeId = 'xlsx:workbook:calculation';
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, calculation: freezeXlsxTree(calculation), meta: rootMeta }),
      dirtyCalculationFields: Object.freeze([...new Set([
        ...ast.dirtyCalculationFields, ...changedFields,
      ])]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(changedFields.map((property) => Object.freeze({
      kind: 'property', nodeId, property, before: previous[property], after: calculation[property],
    }))),
    inverse: Object.freeze({
      kind: 'workbook.setCalculation',
      ...Object.fromEntries(changedFields.map((field) => [
        field,
        previous[field] === undefined && NULLABLE_CALCULATION_FIELDS.has(field)
          ? null
          : previous[field],
      ])),
    }),
  });
}

function applySheetStateMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const sheetIndex = ast.workbook.sheets.findIndex(({ id }) => id === command.sheetId);
  if (sheetIndex < 0) throw new Error(`XLSX sheet was not found: ${command.sheetId}`);
  if (!['visible', 'hidden', 'veryHidden'].includes(command.state)) {
    throw new TypeError(`XLSX sheet state is invalid: ${command.state}`);
  }
  const previous = ast.workbook.sheets[sheetIndex]!;
  if (previous.state === command.state) return noChange(ast);
  const replacement = ast.workbook.sheets.find(({ id, state }) => id !== previous.id && state === 'visible');
  if (command.state !== 'visible' && !replacement) {
    throw new Error('XLSX workbook must retain at least one visible sheet');
  }
  const sheets = [...ast.workbook.sheets];
  sheets[sheetIndex] = Object.freeze({ ...previous, state: command.state });
  const changedViews: any[] = [];
  const views = ast.workbook.views.map((view: Record<string, unknown>) => {
    if (command.state === 'visible' || !replacement
      || (view.activeSheet !== previous.position && view.firstSheet !== previous.position)) return view;
    changedViews.push(view.id);
    return Object.freeze({
      ...view,
      activeSheet: view.activeSheet === previous.position ? replacement.position : view.activeSheet,
      firstSheet: view.firstSheet === previous.position ? replacement.position : view.firstSheet,
    });
  });
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const workbook = Object.freeze({
    ...ast.workbook,
    meta: rootMeta,
    sheets: Object.freeze(sheets),
    views: Object.freeze(views),
    customWorkbookViews: Object.freeze(ast.workbook.customWorkbookViews.map((view: Record<string, unknown>) =>
      command.state !== 'visible' && view.activeSheet === previous.position
        ? Object.freeze({...view, activeSheet:replacement!.position}) : view)),
  });
  const nodeId = `xlsx:sheet:${previous.id}`;
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook,
      preview: updatePreviewSheetState(ast.preview, previous.id, command.state),
      dirtySheetStateIds: Object.freeze([...new Set([...ast.dirtySheetStateIds, previous.id])]),
      dirtyWorkbookViewFields: addDirtyWorkbookViewFields(
        ast.dirtyWorkbookViewFields,
        changedViews.map((viewId) => [viewId, ['firstSheet', 'activeSheet']]),
      ),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId, ...changedViews.map((id) => `xlsx:${id}`)])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId, ...changedViews.map((id) => `xlsx:${id}`)]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId, property: 'state', before: previous.state, after: command.state,
    })]),
    inverse: Object.freeze({
      kind: 'workbook.setSheetState', sheetId: previous.id, state: previous.state,
    }),
  });
}

const WORKBOOK_VIEW_FIELDS = Object.freeze([
  'visibility', 'minimized', 'showHorizontalScroll', 'showVerticalScroll', 'showSheetTabs',
  'x', 'y', 'width', 'height', 'tabRatio', 'firstSheet', 'activeSheet', 'autoFilterDateGrouping',
]);
const NULLABLE_WORKBOOK_VIEW_FIELDS = new Set(['x', 'y', 'width', 'height']);

function applyWorkbookViewMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  if (typeof command.viewId !== 'string' || !/^workbook:view:(0|[1-9]\d*)$/u.test(command.viewId)) {
    throw new TypeError(`Invalid XLSX workbook view id: ${command.viewId}`);
  }
  const viewIndex = ast.workbook.views.findIndex(({ id }: { id: string }) => id === command.viewId);
  if (viewIndex < 0) return undefined;
  validateWorkbookViewMutation(command);
  if (command.firstSheet !== undefined && !ast.workbook.sheets[command.firstSheet])
    throw new RangeError('XLSX workbook view first sheet is outside the sheet range');
  if (command.activeSheet !== undefined && ast.workbook.sheets[command.activeSheet]?.state !== 'visible')
    throw new RangeError('XLSX workbook view active sheet must be visible');
  const previous = ast.workbook.views[viewIndex];
  const nextView = { ...previous };
  const changedFields = [];
  for (const field of WORKBOOK_VIEW_FIELDS) {
    if (command[field] === undefined) continue;
    if (NULLABLE_WORKBOOK_VIEW_FIELDS.has(field) && command[field] === null) delete nextView[field];
    else nextView[field] = command[field];
    if (nextView[field] !== previous[field]) changedFields.push(field);
  }
  if (changedFields.length === 0) return noChange(ast);
  const views = [...ast.workbook.views];
  views[viewIndex] = Object.freeze(nextView);
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const nodeId = `xlsx:${previous.id}`;
  const inverse = { kind: 'workbook.setView' as const, viewId: previous.id };
  for (const field of changedFields) {
    inverse[field as keyof typeof inverse] = NULLABLE_WORKBOOK_VIEW_FIELDS.has(field) && previous[field] === undefined
      ? null
      : previous[field];
  }
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta, views: Object.freeze(views) }),
      dirtyWorkbookViewFields: addDirtyWorkbookViewFields(
        ast.dirtyWorkbookViewFields,
        [[previous.id, changedFields]],
      ),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(changedFields.map((property) => Object.freeze({
      kind: 'property', nodeId, property, before: previous[property], after: nextView[property],
    }))),
    inverse: Object.freeze(inverse),
  });
}

function validateWorkbookViewMutation(command: SpreadsheetEdit) {
  if (command.visibility !== undefined && !['visible', 'hidden', 'veryHidden'].includes(command.visibility)) {
    throw new TypeError(`XLSX workbook view visibility is invalid: ${command.visibility}`);
  }
  for (const field of ['minimized', 'showHorizontalScroll', 'showVerticalScroll', 'showSheetTabs', 'autoFilterDateGrouping']) {
    if (command[field] !== undefined && typeof command[field] !== 'boolean') {
      throw new TypeError(`XLSX workbook view ${field} must be a boolean`);
    }
  }
  for (const field of ['x', 'y']) validateViewInteger(command[field], field, -0x8000_0000, 0x7FFF_FFFF, true);
  for (const field of ['width', 'height', 'firstSheet', 'activeSheet']) {
    validateViewInteger(command[field], field, 0, 0xFFFF_FFFF, field === 'width' || field === 'height');
  }
  validateViewInteger(command.tabRatio, 'tabRatio', 0, 1_000, false);
}

function validateViewInteger(value: number | string, field: string, minimum: number, maximum: number, nullable: boolean) {
  if (value === undefined || (nullable && value === null)) return;
  if (!Number.isSafeInteger(value) || (value as number) < minimum || (value as number) > maximum) {
    throw new TypeError(`XLSX workbook view ${field} is invalid: ${value}`);
  }
}

function addDirtyWorkbookViewFields(current: Record<string, any>, additions: any[]) {
  const next = Object.fromEntries(Object.entries(current).map(([viewId, fields]) => [viewId, [...fields]]));
  for (const [viewId, fields] of additions) next[viewId] = [...new Set([...(next[viewId] ?? []), ...fields])];
  return Object.freeze(Object.fromEntries(Object.entries(next).map(([viewId, fields]) => [
    viewId, Object.freeze(fields),
  ])));
}

function updatePreviewSheetState(preview: Record<string, any>, sheetId: string, state: Record<string, any>) {
  return Object.freeze({
    ...preview,
    workbook: Object.freeze({
      ...preview.workbook,
      sheets: Object.freeze(preview.workbook.sheets.map((sheet: Record<string, any>) => (
        sheet.id === sheetId ? Object.freeze({ ...sheet, state }) : sheet
      ))),
    }),
  });
}

function applyColumnPropertiesMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  validateColumnEdit(command as Parameters<typeof validateColumnEdit>[0]);
  const sheet = ast.workbook.sheets.find(({ id }) => id === command.sheetId);
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!sheet || !worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  const effective = new Map();
  for (const range of worksheet.columnRanges) {
    for (let column = range.min; column <= range.max; column += 1) {
      effective.set(column, { ...range, min: column, max: column });
    }
  }
  for (let column = command.min; column <= command.max; column += 1) {
    const value = effective.get(column) ?? { min: column, max: column };
    for (const field of ['width', 'styleIndex']) {
      if (command[field] === null) delete value[field];
      else if (command[field] !== undefined) value[field] = command[field];
    }
    for (const field of ['hidden', 'bestFit', 'customWidth', 'phonetic', 'collapsed']) {
      if (command[field] === null) value[field] = false;
      else if (command[field] !== undefined) value[field] = command[field];
    }
    if (command.outlineLevel === null) value.outlineLevel = 0;
    else if (command.outlineLevel !== undefined) value.outlineLevel = command.outlineLevel;
    if (command.width !== undefined && command.customWidth === undefined) value.customWidth = command.width !== null;
    if (columnRangeHasProperties(value)) effective.set(column, value);
    else effective.delete(column);
  }
  const columnRanges = normalizeColumnRanges(effective);
  if (JSON.stringify(worksheet.columnRanges) === JSON.stringify(columnRanges)) return noChange(ast);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(sheet.id, Object.freeze({
    ...worksheet,
    columnRanges,
    format: worksheetFormatWithOutlineCaches(worksheet, worksheet.rows, columnRanges),
    meta: markXlsxNodeEdited(worksheet.meta),
  }));
  const nodeId = `xlsx:columns:${sheet.id}:${command.min}:${command.max}`;
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  dirtyNodeIds.add(nodeId);
  const rootMeta = markXlsxNodeEdited(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      dirtyColumnSpans: mergeColumnSpans(ast.dirtyColumnSpans, {
        sheetId: sheet.id, min: command.min, max: command.max,
      }),
      dirtyNodeIds: Object.freeze([...dirtyNodeIds]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'replace-range', nodeId, before: worksheet.columnRanges, after: columnRanges,
    })]),
    inverse: columnRangeInverse(sheet.id, command.min, command.max, worksheet.columnRanges),
  });
}

function normalizeColumnRanges(effective: Record<string, any>) {
  const ranges: any[] = [];
  for (const [column, value] of [...effective.entries()].sort(([left], [right]) => left - right)) {
    const properties = columnRangeProperties(value);
    const previous = ranges.at(-1);
    if (previous && previous.max + 1 === column
      && JSON.stringify(columnRangeProperties(previous)) === JSON.stringify(properties)) {
      previous.max = column;
    } else {
      ranges.push({ min: column, max: column, ...properties });
    }
  }
  return Object.freeze(ranges.map((range) => Object.freeze(range)));
}

function columnRangeProperties(range: Record<string, unknown>) {
  const properties: Record<string, any> = {};
  for (const field of ['width', 'styleIndex', 'hidden', 'bestFit', 'customWidth', 'phonetic', 'outlineLevel', 'collapsed']) {
    if (range[field] !== undefined) properties[field] = range[field];
  }
  return properties;
}

function columnRangeHasProperties(range: Record<string, any>) {
  return range.width !== undefined || range.styleIndex !== undefined || range.hidden || range.bestFit
    || range.customWidth || range.phonetic || range.outlineLevel > 0 || range.collapsed;
}

function mergeColumnSpans(current: any[], next: any) {
  const spans = [...current, Object.freeze(next)].sort((left, right) => left.sheetId.localeCompare(right.sheetId) || left.min - right.min);
  const merged = [];
  for (const span of spans) {
    const previous = merged.at(-1);
    if (previous?.sheetId === span.sheetId && span.min <= previous.max + 1) {
      previous.max = Math.max(previous.max, span.max);
    } else merged.push({ ...span });
  }
  return Object.freeze(merged.map((span) => Object.freeze(span)));
}

function columnRangeCommand(sheetId: string, min: number, max: number, range: Record<string, any>) {
  const command: Record<string, any> = { kind: 'sheet.setColumnProperties' as const, sheetId, min, max };
  for (const field of ['width', 'styleIndex']) if (range[field] !== undefined) command[field] = range[field];
  for (const field of ['hidden', 'bestFit', 'customWidth', 'phonetic', 'collapsed']) if (range[field]) command[field] = true;
  if (range.outlineLevel > 0) command.outlineLevel = range.outlineLevel;
  return command;
}

function columnRangeInverse(sheetId: string, min: number, max: number, ranges: any[]) {
  const reset = Object.freeze({
    kind: 'sheet.setColumnProperties', sheetId, min, max,
    width: null, styleIndex: null, hidden: null, bestFit: null, customWidth: null,
    phonetic: null, outlineLevel: null, collapsed: null,
  });
  const commands: SpreadsheetEdit[] = [reset];
  for (const range of ranges) {
    const overlapMin = Math.max(min, range.min);
    const overlapMax = Math.min(max, range.max);
    if (overlapMin <= overlapMax) commands.push(Object.freeze(columnRangeCommand(
      sheetId, overlapMin, overlapMax, range,
    )));
  }
  return Object.freeze({ kind: 'document.batch', commands: Object.freeze(commands) });
}

function applyRowPropertiesMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  validateRowEdit(command as Parameters<typeof validateRowEdit>[0]);
  const sheet = ast.workbook.sheets.find(({ id }) => id === command.sheetId);
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!sheet || !worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  type Row = import('../spreadsheet/spreadsheetTypes.js').XlsxWorksheetRowModel & {declaredCustomHeight?:boolean};
  const previous: Row | undefined = worksheet.rows.find(({ index }: { index: number }) => index === command.row);
  const base: Row = previous ?? defaultWorksheetRow(sheet.id, command.row);
  const visibility = command.hidden !== undefined && (worksheet.autoFilter || worksheet.filterVisibility || worksheet.tables.some((table: any[])=>table.filter))
    ? xlsxFilterVisibility(worksheet) : undefined;
  const nextRow = { ...base };
  if (base.dyDescent !== undefined) nextRow.customHeight = base.declaredCustomHeight ?? false;
  for (const field of ['styleIndex', 'height', 'dyDescent'] as const) {
    if (command[field] === null) delete nextRow[field];
    else if (command[field] !== undefined) nextRow[field] = command[field];
  }
  for (const field of ['customFormat', 'hidden', 'customHeight', 'collapsed', 'thickTop', 'thickBottom', 'phonetic'] as const) {
    if (command[field] === null) nextRow[field] = false;
    else if (command[field] !== undefined) nextRow[field] = command[field];
  }
  if (command.outlineLevel === null) nextRow.outlineLevel = 0;
  else if (command.outlineLevel !== undefined) nextRow.outlineLevel = command.outlineLevel;
  if (command.styleIndex !== undefined && command.customFormat === undefined) nextRow.customFormat = command.styleIndex !== null;
  if (command.height !== undefined && command.customHeight === undefined) nextRow.customHeight = command.height !== null;
  if (nextRow.dyDescent !== undefined) {
    nextRow.declaredCustomHeight = nextRow.customHeight;
    nextRow.customHeight = true;
  } else if (base.dyDescent !== undefined) delete nextRow.declaredCustomHeight;
  let filterVisibility = worksheet.filterVisibility;
  let manualChanged = false;
  if (visibility) {
    const edit = editXlsxManualRowVisibility(worksheet, {row:command.row,hidden:command.hidden}, visibility, ast.sharedStrings, ast.conditionalStyles,xlsxCalendarSystem(ast.workbook));
    filterVisibility = edit.visibility;
    manualChanged = edit.changed;
    nextRow.hidden = filterVisibility.manual.has(command.row) || filterVisibility.excluded.has(command.row);
  }
  if (!manualChanged && JSON.stringify(previous ?? base) === JSON.stringify(nextRow)) {
    return visibility ? Object.freeze({ ...noChange(ast), validateMaterialization: true }) : noChange(ast);
  }

  const rows = worksheet.rows.filter(({ index }: { index: number }) => index !== command.row);
  const hasCells = worksheet.cells.some(({ row }: { row: number }) => row === command.row);
  if (hasCells || rowHasProperties(nextRow)) rows.push(Object.freeze(nextRow));
  rows.sort((left: Record<string, any>, right: Record<string, any>) => left.index - right.index);
  const worksheets = new Map(ast.worksheets);
  const nodeId = `xlsx:row:${sheet.id}:${command.row}`;
  worksheets.set(sheet.id, Object.freeze({
    ...worksheet,
    ...(filterVisibility ? { filterVisibility } : {}),
    rows: Object.freeze(rows),
    format: worksheetFormatWithOutlineCaches(worksheet, rows, worksheet.columnRanges),
    meta: markXlsxNodeEdited(worksheet.meta),
  }));
  const editMap = new Map(ast.rowEdits.map((edit: SpreadsheetEdit) => [`${edit.sheetId}\0${edit.row}`, edit]));
  const pending = editMap.get(`${sheet.id}\0${command.row}`) as Record<string, any>;
  editMap.set(`${sheet.id}\0${command.row}`, Object.freeze({
    ...pending, ...structuredClone(command), ...(visibility ? { hidden: nextRow.hidden || null } : {}),
    ...(command.height !== undefined && command.customHeight === undefined && pending?.customHeight !== undefined
      ? { customHeight: command.height === null ? null : true } : {}),
  }));
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  dirtyNodeIds.add(nodeId);
  const rootMeta = markXlsxNodeEdited(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      rowEdits: Object.freeze([...editMap.values()]),
      dirtyNodeIds: Object.freeze([...dirtyNodeIds]),
    }),
    changed: true,
    ...(visibility ? { validateMaterialization: true } : {}),
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: previous ? 'replace' : 'insert', nodeId, before: previous, after: Object.freeze(nextRow),
    })]),
    inverse: Object.freeze({
      kind: 'sheet.setRowProperties', sheetId: sheet.id, row: command.row,
      styleIndex: previous?.styleIndex ?? null,
      height: previous?.height ?? null,
      customFormat: previous?.customFormat ?? null,
      hidden: visibility ? visibility.manual.has(command.row) : previous?.hidden ?? null,
      customHeight: previous?.declaredCustomHeight ?? previous?.customHeight ?? null,
      outlineLevel: previous?.outlineLevel ?? null,
      collapsed: previous?.collapsed ?? null,
      thickTop: previous?.thickTop ?? null,
      thickBottom: previous?.thickBottom ?? null,
      phonetic: previous?.phonetic ?? null,
      dyDescent: previous?.dyDescent ?? null,
    }),
  });
}

function applyFilterColumnMutation(ast: SpreadsheetSnapshot, command: SpreadsheetEdit, refreshVisibility = false) {
  const sheetId = command.sheetId;
  const sheet = ast.worksheets.get(sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${sheetId}`);
  let styles = ast.conditionalStyles;
  let styleEdit;
  if (command.color !== undefined) {
    if (command.criteria?.kind !== 'color' || typeof command.criteria.cellColor !== 'boolean')
      throw new Error('请输入有效的颜色筛选条件');
    const cellColor = command.criteria.cellColor;
    const style = conditionalStyle(cellColor ? { fill: command.color } : { color: command.color });
    let index = styles.findIndex((item: any) => xlsxFilterRgb(item,cellColor) === xlsxFilterRgb(style!,cellColor));
    if (index < 0) {
      index = styles.length;
      styles = Object.freeze([...styles,style]);
      styleEdit = Object.freeze({ index,style });
    }
    command = { ...command, criteria: { kind:'color',cellColor,differentialFormatId:index } };
  }
  const table = command.tableId && sheet.tables.find((item: Record<string, unknown>)=>item.id===command.tableId);
  if (command.tableId && (!table?.filter || table.filter.reference!==command.reference)) {
    throw new Error('表格筛选范围已改变，请重新打开筛选。');
  }
  const replacing = command.kind==='sheet.setAutoFilter';
  const reapply=command.kind==='sheet.setAutoFilterColumn' && command.criteria?.kind==='reapply';
  const previousFilter = table ? table.filter : sheet.autoFilter;
  if(reapply && (!previousFilter?.reference || command.reference!==previousFilter.reference ||
      !previousFilter.columns.some((c: Record<string, unknown>)=>c.columnId===command.columnId && c.criteria)))
    throw new Error('筛选区域或条件已更改，请重新选择。');
  const dateSystem=xlsxCalendarSystem(ast.workbook);
  const strict=ast.workbook.conformance==='strict';
  const refreshed=reapply?refreshedFilter(sheet,previousFilter,command.criteria.asOf,dateSystem,strict):undefined;
  const edit: SpreadsheetEdit = reapply ? {reference:previousFilter.reference,thresholds:refreshed!.changes} :
    refreshVisibility ? {reference:sheet.autoFilter.reference} :
    replacing ? normalizeXlsxAutoFilter(command.filter,sheetId,dateSystem,strict) : normalizeXlsxFilterColumn({columnId:command.columnId,reference:command.reference,criteria:command.criteria},sheet);
  if(edit.criteria?.kind==='top10'||edit.criteria?.kind==='dynamic'){
    // Calculate against all data rows, including rows hidden by another
    // column. Cached thresholds supplied by a client are never authoritative.
    const single={reference:edit.reference,columns:[{columnId:edit.columnId,criteria:edit.criteria}]};
    (edit as Record<string, any>).criteria=refreshedFilter(sheet,single,command.criteria.asOf,dateSystem,strict).filter.columns[0]!.criteria;
  }
  if (edit.criteria?.kind === 'color' && !styles[edit.criteria.differentialFormatId])
    throw new Error('筛选引用的颜色样式不存在');
  if (!refreshVisibility && !reapply && previousFilter) {
    const replacingRange = replacing || previousFilter.reference !== edit.reference;
    if ((replacingRange && previousFilter.sortState?.richConditions?.length) || previousFilter.columns.some(
      (column: Record<string, any>)=>column.criteria?.kind==='rich' && (replacingRange || column.columnId===edit.columnId)))
      throw new Error('XLSX cannot replace rich filter or sort settings with ordinary criteria');
  }
  const nextFilter = reapply ? refreshed!.filter : refreshVisibility ? previousFilter : replacing ? edit.replacement ?? undefined :
    updateXlsxFilterColumn(previousFilter,{reference:edit.reference,columnId:edit.columnId,criteria:edit.criteria},table?.id ?? sheetId);
  if (!refreshVisibility && !reapply && nextFilter===previousFilter) return Object.freeze({...noChange(ast),validateMaterialization:true});
  const autoFilter = table ? sheet.autoFilter : nextFilter;
  const tables = table ? Object.freeze(sheet.tables.map((item: any)=>item===table ? Object.freeze({...item,filter:nextFilter}) : item)) : sheet.tables;
  const clearKnown=command.kind==='sheet.setAutoFilterColumn' && command.criteria===null && command.clearFilteredRows===true;
  let previousVisibility=previousTableFilterVisibility(sheet,table,ast.sharedStrings,ast.conditionalStyles,dateSystem,reapply||clearKnown,undefined,ast);
  if(command.importedRowVisibility!==undefined){
    if(!clearKnown||!previousFilter||previousFilter.reference!==command.reference||sheet.protection?.sheet)
      throw new Error('只能在未保护的筛选范围内确认隐藏行。');
    previousVisibility=resolveImportedFilterRows(sheet,previousFilter,previousVisibility,command.importedRowVisibility);
  }
  if(reapply && !refreshed!.changes.length){
    // A first explicit reapply may establish ownership of imported hidden
    // rows even if the list of visible cells is unchanged.
    const before=xlsxFilterVisibility(sheet);
    refreshVisibility=sheet.properties?.filterMode===true&&before.unattributed.size===previousVisibility.unattributed.size
      &&before.excluded.size===previousVisibility.excluded.size;
  }
  const filterVisibility = nextXlsxFilterVisibility({...sheet,tables,filterVisibility:previousVisibility},
    autoFilter,ast.sharedStrings,styles,dateSystem,ast.metadataCatalog?.richValues?.values,ast);
  const sourceRows = new Map<number, Record<string, any>>(sheet.rows.map((row: Record<string, unknown>) => [row.index, row]));
  const materialized = new Set(sheet.cells.map((cell: Record<string, unknown>) => cell.row));
  const editedRows = new Map<string, Record<string, any>>(ast.rowEdits.map((row: Record<string, unknown>) => [`${row.sheetId}\0${row.row}`, row]));
  const rows = new Map<number, Record<string, any>>(sourceRows);
  const filterNode = `xlsx:autofilter:${table?.id ?? sheetId}`;
  const changedNodeIds = refreshVisibility ? [] : [filterNode];
  const structuralChanges: Record<string, any>[] = refreshVisibility ? [] : [Object.freeze({
    kind: 'property', nodeId: filterNode, property: 'autoFilter', before: previousFilter, after: nextFilter,
  })];
  for (const index of new Set<number>([...sourceRows.keys(), ...filterVisibility.excluded as Set<number>])) {
    const previous = sourceRows.get(index) as Record<string, any>;
    const hidden = filterVisibility.manual.has(index) || filterVisibility.excluded.has(index) || filterVisibility.unattributed.has(index);
    if ((previous?.hidden ?? false) === hidden) continue;
    const row = Object.freeze({ ...(previous ?? defaultWorksheetRow(sheetId, index)), hidden });
    if (rowHasProperties(row as Parameters<typeof rowHasProperties>[0]) || materialized.has(index)) rows.set(index, row);
    else rows.delete(index);
    const key = `${sheetId}\0${index}`;
    editedRows.set(key, Object.freeze({
      ...editedRows.get(key), kind: 'sheet.setRowProperties', sheetId, row: index, hidden: hidden || null,
    }));
    const nodeId = `xlsx:row:${sheetId}:${index}`;
    changedNodeIds.push(nodeId);
    structuralChanges.push(Object.freeze({
      kind: 'property', nodeId, property: 'hidden', before: previous?.hidden ?? false, after: hidden,
    }));
  }
  if (refreshVisibility && !changedNodeIds.length) return noChange(ast);
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const database = !table && edit.reference && sheet.autoFilter?.reference !== edit.reference && ast.workbook.definedNames.find((name: Record<string, any>) =>
    name.scope.sheetId === sheetId && name.name.toLowerCase() === '_xlnm._filterdatabase');
  const databaseFormula = database && `'${sheet.name.replaceAll("'", "''")}'!${edit.reference.replace(/([A-Z]+)([0-9]+)/gu, '$$$1$$$2')}`;
  const workbook = Object.freeze({
    ...ast.workbook, meta: rootMeta,
    ...(database ? { definedNames: Object.freeze(ast.workbook.definedNames.map((name: Record<string, unknown>) =>
      name === database ? Object.freeze({ ...name, formula: databaseFormula }) : name)) } : {}),
  });
  const worksheets = new Map(ast.worksheets);
  worksheets.set(sheetId, Object.freeze({
    ...sheet, autoFilter, tables, filterVisibility, rows: Object.freeze([...rows.values()].sort((left: Record<string, any>, right: Record<string, any>) => left.index - right.index)),
    properties: Object.freeze({ ...sheet.properties, filterMode: Boolean(autoFilter?.columns.some((column: Record<string, unknown>)=>column.criteria)
      || tables.some((item: any[])=>(item.filter as Record<string, any>)?.columns.some((column: Record<string, unknown>)=>column.criteria))) }),
    meta: markXlsxNodeEdited(sheet.meta),
  }));
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta: rootMeta, workbook, worksheets,
      conditionalStyles: styles,
      ...(styleEdit ? { differentialStyleEdits: Object.freeze([...ast.differentialStyleEdits,styleEdit]) } : {}),
      rowEdits: Object.freeze([...editedRows.values()]),
      filterEdits: refreshVisibility ? ast.filterEdits : Object.freeze([...ast.filterEdits, Object.freeze({
        ...edit, sheetId, ...(table ? {tableId:table.id} : {}),
        ...(database ? { database: { name: database.name, formula: databaseFormula } } : {}),
      })]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    }),
    changed: true,
    validateMaterialization: true,
    changedNodeIds: Object.freeze(changedNodeIds),
    structuralChanges: Object.freeze(structuralChanges),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
}

function worksheetFormatWithOutlineCaches(worksheet: Record<string, any>, rows: any[], columnRanges: readonly any[]) {
  const format = worksheet.format ?? {
    baseColumnWidth: 8,
    defaultRowHeight: 15,
    customHeight: false,
    zeroHeight: false,
    thickTop: false,
    thickBottom: false,
  };
  return Object.freeze({
    ...format,
    outlineLevelRow: Math.max(0, ...rows.map(({ outlineLevel = 0 }) => outlineLevel)),
    outlineLevelColumn: Math.max(0, ...columnRanges.map(({ outlineLevel = 0 }) => outlineLevel)),
  });
}

export function assertCellDestination(ast: SpreadsheetSnapshot, worksheet: Record<string, any>, reference: XlsxCellReference, address: string) {
  if (ast.workbook.advancedData?.pivotTables?.some((table: Record<string, any>)=>{
    if (table.sourcePart!==worksheet.partPath || !table.location?.reference) return false;
    const range=parseXlsxCellRangeReference(table.location.reference);
    if(table.pageFields?.length===1&&reference.row===range.start.row-2&&reference.column>=range.start.column&&
      reference.column<=range.start.column+1&&ast.workbook.advancedData.pivotCacheDefinitions?.some((cache: Record<string, any>)=>
        cache.cacheId===table.cacheId&&cache.source.kind==='external'&&ast.workbook.connections?.some((connection: Record<string, any>)=>
          connection.connectionId===cache.source.connectionId&&connection.localSpec&&!connection.deleted)))return true;
    return reference.row>=range.start.row && reference.row<=range.end.row
      && reference.column>=range.start.column && reference.column<=range.end.column;
  })) throw Object.assign(new Error('无法直接编辑透视表单元格 '+address+'。'),
    {code:'XLSX_PIVOT_CELL',cell:address,retryable:false});
  const mergedRange = mergedRangeCoveringCell(worksheet, reference.row, reference.column);
  if (mergedRange && address !== mergedRange.topLeftCell) {
    throw Object.assign(new Error(`XLSX cell ${address} is covered by merged range ${mergedRange.reference}`),
      {code:'XLSX_MERGED_CELL',cell:address,range:mergedRange.reference,anchor:mergedRange.topLeftCell,retryable:false});
  }
}

function planCellMutation(ast: SpreadsheetSnapshot, mutation: Record<string, any>) {
  const sheet = ast.workbook.sheets.find(({ id, name }) => id === mutation.sheet || name === mutation.sheet);
  if (!sheet) throw new Error(`XLSX worksheet was not found: ${mutation.sheet}`);
  if (sheet.kind !== 'worksheet') throw new Error(`XLSX ${sheet.kind} ${sheet.name} does not expose an editable cell grid`);
  const worksheet = ast.worksheets.get(sheet.id);
  if (worksheet?.opaqueSource) {
    const diagnosis = ast.parseDiagnostics!.find(({ partPath }: Record<string, any>) => partPath === sheet.partPath);
    throw new Error(`XLSX worksheet ${sheet.name} cannot be edited: ${(diagnosis as Record<string, any>)?.message ?? 'unreadable source'}`);
  }
  const reference = parseXlsxCellReference(mutation.cell);
  validateXlsxTypedCellContent(mutation.content, mutation.formula, ast.sharedStrings.length,
    xlsxCalendarSystem(ast.workbook), mutation.cell);
  if (mutation.content.kind === 'date' && ast.workbook.conformance !== 'strict')
    xlsxIsoDateSerial(mutation.content.iso, xlsxCalendarSystem(ast.workbook));
  assertCellDestination(ast, worksheet, reference, mutation.cell);
  const previous = cellAt<XlsxWorksheetCellModel & {opaqueValue?:boolean}>(worksheet.cells,reference);
  const cellIdentity = { id: `${sheet.id}:cell:${mutation.cell}`, reference: mutation.cell, row: reference.row, column: reference.column };
  const metadata = ast.metadataCatalog ? planXlsxScalarMetadata(ast, sheet.id, previous, cellIdentity, mutation.content, mutation.formula) : undefined;
  const content = canonicalXlsxCellContent(metadata?.content ?? mutation.content, xlsxCalendarSystem(ast.workbook));
  const nextSemantic = semanticCell(ast.workbook, sheet.id, mutation.cell, reference, content, mutation.formula, metadata?.cells?.get(mutation.cell) ?? previous);
  if (!metadata?.write && sameCell(previous, nextSemantic, mutation.materializeKind)) return noChange(ast);
  if (previous?.opaqueValue) refuseOpaqueValue(mutation.cell);
  const chain=ast.workbook.calculationChain;
  if (chain?.opaquePayload && (previous?.formula || nextSemantic?.formula)) refuseChainRewrite(chain.partPath);
  const nodeId = `xlsx:cell:${sheet.id}:${mutation.cell}`;
  const metadataPlan = ast.metadataCatalog ? metadata?.write ?? { additions: [], patches: [] } : undefined;
  const preserve=chain?.opaquePayload ? {preserveChain:true} : undefined;
  const edit = Object.freeze(mutation.materializeKind === 'sheet.setCell' && content === mutation.content ? {
    kind: 'sheet.setCell', sheet: sheet.id, cell: mutation.cell, value: mutation.value, ...preserve,
    ...(metadataPlan ? { metadataPlan } : {}),
    ...(mutation.formula === undefined ? {} : { formula: mutation.formula }),
  } : {
    kind: 'sheet.setTypedCell', sheetId: sheet.id, cell: mutation.cell, content, ...preserve,
    ...(metadataPlan ? { metadataPlan } : {}),
    ...(mutation.formula === undefined ? {} : { formula: mutation.formula }),
  });
  return Object.freeze({
    sheetId:sheet.id, nodeId, edit, metadata, address:mutation.cell, reference, content,
    formula:mutation.formula, nextSemantic, previous,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: previous && nextSemantic ? 'replace' : previous ? 'delete' : 'insert',
      nodeId,
      before: previous,
      after: nextSemantic,
    })]),
    inverse: Object.freeze(metadata?.write ? { kind: 'xlsx.internal.restore', commandKind: edit.kind } : previous ? {
      kind: 'sheet.setTypedCell', sheetId: sheet.id, cell: mutation.cell,
      content: previous.content ?? { kind: 'blank' },
      ...(previous.formula ? { formula: previous.formula } : {}),
    } : {
      kind: 'sheet.setTypedCell', sheetId: sheet.id, cell: mutation.cell, content: { kind: 'blank' },
    }),
  });
}

// A newly materialized cell can inherit a number format, font and protection
// without having an explicit s attribute. Bind it before publishing the AST.
function bindInheritedCellStyles(ast: SpreadsheetSnapshot, sheet: Record<string, any>, plans: any[]) {
  let presentations = sheet.cellPresentations;
  const styles = new Map();
  for (const {previous,nextSemantic:cell} of plans) {
    if (previous || !cell || presentations.has(cell.reference)) continue;
    const row = sheet.rows[rowOffset(sheet.rows,cell.row)];
    const rowStyle = row?.index === cell.row && row.customFormat ? row.styleIndex : undefined;
    const columnStyle = sheet.columnRanges.findLast((c: Record<string, any>)=>c.min<=cell.column && c.max>=cell.column)?.styleIndex;
    const index = rowStyle ?? columnStyle;
    if (index === undefined) continue;
    if (!styles.has(index)) styles.set(index,resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,index));
    const resolvedStyle = styles.get(index);
    if (presentations === sheet.cellPresentations) presentations = new Map(presentations);
    presentations.set(cell.reference,Object.freeze({
      effectiveStyleIndex:index, resolvedStyle,
      styleSource:Object.freeze({kind:rowStyle!==undefined?'row':'column',row:rowStyle,column:columnStyle}),
      ...xlsxCellDisplayPresentation(cell.content,resolvedStyle.numberFormat.code,xlsxCalendarSystem(ast.workbook)),
    }));
  }
  return presentations;
}

function commitCellMutations(ast: SpreadsheetSnapshot, plans: any[]) {
  const { sheetId, metadata } = plans[0];
  const worksheet = ast.worksheets.get(sheetId);
  if(worksheet.pages) return updatePagedWorksheet(ast,worksheet,worksheet.pages.patch(plans.map(plan=>({
    ...plan.reference,value:plan.nextSemantic}))),plans.map(plan=>plan.nodeId));
  const sharedStrings = updateSharedStringReferences(ast.sharedStrings, plans);
  const changed = new Set(plans.map(plan => plan.address));
  const cells = worksheet.cells.slice();
  if (plans.length === 1) {
    const { previous,reference,nextSemantic } = plans[0];
    const index = cellOffset(cells,reference);
    if (previous && nextSemantic) cells[index] = nextSemantic;
    else if (previous) cells.splice(index,1);
    else if (nextSemantic) cells.splice(index,0,nextSemantic);
  } else {
    let write = 0;
    for (const cell of cells) if (!changed.has(cell.reference)) cells[write++] = cell;
    cells.length = write;
    for (const plan of plans) if (plan.nextSemantic) cells.push(plan.nextSemantic);
    cells.sort((a: Record<string, any>,b: Record<string, any>) => a.row - b.row || a.column - b.column);
  }
  Object.freeze(cells);
  inheritGroups(worksheet.cells,cells);
  const worksheets = new Map(ast.worksheets);
  const shape = updateGridShape(worksheet,cells,plans);
  const cellPresentations = bindInheritedCellStyles(ast,worksheet,plans);
  worksheets.set(sheetId,Object.freeze({ ...worksheet, cells, cellPresentations,
    ...(shape && { rows:shape.rows, dimension:shape.dimension }), meta:markXlsxNodeEdited(worksheet.meta) }));
  const boundary = ast.gridEdits.findLastIndex(({ kind }: { kind: string }) => ['sheet.insertRows','sheet.insertColumns','sheet.mergeCells','sheet.unmergeCells','sheet.compactDataRows','sheet.appendRecordGrid','sheet.writeAnalysisCells'].includes(kind));
  const gridEdits = ast.gridEdits.filter((item: Record<string, unknown>,index: number) => ast.metadataCatalog || index <= boundary
    || (item.sheetId ?? item.sheet) !== sheetId || !changed.has(item.cell));
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  for (const {edit,nodeId} of plans) {
    gridEdits.push(edit);
    dirtyNodeIds.add(nodeId);
  }
  const meta = markXlsxNodeEdited(ast.meta);
  return Object.freeze({
    ...ast, meta, workbook: Object.freeze({ ...ast.workbook,meta }), worksheets,
    sharedStrings,
    ...(sharedStrings !== ast.sharedStrings && {sharedStringCountsDirty:true}),
    metadataCatalog: metadata?.catalog ?? ast.metadataCatalog,
    preview: updatePreviewCells(ast, worksheets.get(sheetId), sheetId, plans, shape!),
    dirtyNodeIds: Object.freeze([...dirtyNodeIds]),
    gridEdits: Object.freeze(gridEdits),
    formulaCacheEdits: Object.freeze(ast.formulaCacheEdits.filter((edit: SpreadsheetEdit) => edit.sheetId !== sheetId || !changed.has(edit.reference))),
  });
}

function cellMutations(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  if (command.kind === 'sheet.setTypedCell') {
    return [normalizeMutation(command.sheetId, command.cell, command.content, command.formula, 'sheet.setTypedCell')];
  }
  if (command.kind === 'sheet.setCell') {
    if (command.richTextEdits && typeof command.value === 'string' && command.formula === undefined) {
      const sheet = ast.workbook.sheets.find(({id,name}) => id === command.sheet || name === command.sheet);
      const prior = ast.worksheets.get(sheet?.id!)?.cells.find((cell: XlsxWorksheetCellModel) => cell.reference === command.cell)?.content;
      const source = prior?.kind === 'sharedString' ? ast.sharedStrings?.[prior.index] : prior?.value;
      const rich = {kind:'inlineString',value:editXlsxRichString(source,command.richTextEdits,command.value)};
      return [normalizeMutation(command.sheet,command.cell,rich,undefined,'sheet.setTypedCell')];
    }
    return [normalizeMutation(command.sheet, command.cell, typedContent(command.value, command.formula), command.formula, 'sheet.setCell', command.value)];
  }
  if (command.kind !== 'sheet.setRange') return undefined;
  if (!Array.isArray(command.values) || command.values.length === 0) throw new TypeError('XLSX range values must be a non-empty matrix');
  const start = parseXlsxCellReference(command.startCell);
  const width = command.values[0]?.length;
  if (!width || command.values.some((row) => !Array.isArray(row) || row.length !== width)) throw new TypeError('XLSX range values must be rectangular');
  const mutations = [];
  for (const [rowOffset, row] of command.values.entries()) {
    for (const [columnOffset, value] of row.entries()) {
      const cell = cellReference(start.row + rowOffset, start.column + columnOffset);
      mutations.push(normalizeMutation(command.sheet, cell, typedContent(value), undefined, 'sheet.setCell', value));
    }
  }
  return mutations;
}

function normalizeMutation(sheet: string, cell: string, content: Record<string, any>, formula: Record<string, any> | undefined, materializeKind: string, value?: unknown) {
  if (typeof sheet !== 'string' || !sheet) throw new TypeError('XLSX sheet identity must be non-empty text');
  cell = formatXlsxCellReference(parseXlsxCellReference(cell));
  if (!content || typeof content !== 'object' || Array.isArray(content) || typeof content.kind !== 'string') {
    throw new TypeError('XLSX typed cell content is required');
  }
  return Object.freeze({
    sheet, cell, content: freezeXlsxTree(structuredClone(content)), materializeKind,
    ...(materializeKind === 'sheet.setCell' ? { value } : {}),
    ...(formula === undefined ? {} : { formula: freezeXlsxTree(structuredClone(formula)) }),
  });
}

// Shared with the read-only availability projection. Never build an edit draft here.
export function validateScalarInput(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const [mutation] = cellMutations(ast, command)!;
  validateXlsxTypedCellContent(mutation!.content as Parameters<typeof validateXlsxTypedCellContent>[0], mutation!.formula as Parameters<typeof validateXlsxTypedCellContent>[1], ast.sharedStrings.length,
    xlsxCalendarSystem(ast.workbook), mutation!.cell);
  if (mutation!.content.kind === 'date' && ast.workbook.conformance !== 'strict')
    xlsxIsoDateSerial(mutation!.content.iso, xlsxCalendarSystem(ast.workbook));
  const worksheet = ast.worksheets.get(mutation!.sheet);
  if (worksheet) assertCellDestination(ast,worksheet,parseXlsxCellReference(mutation!.cell),mutation!.cell);
}

// Report only the offending address and field. A failed edit may contain
// private cell contents or a formula, so never echo the supplied value.
export function scalarFailure(error: Record<string, any>, command: SpreadsheetEdit) {
  const code=error.code ?? (error instanceof RangeError || error instanceof TypeError ? 'XLSX_INVALID_ARGUMENT' : 'XLSX_COMMAND_FAILED');
  let validAddress=true;
  try { parseXlsxCellReference(command.cell); } catch { validAddress=false; }
  const destination=!validAddress || code==='XLSX_MERGED_CELL' || code==='XLSX_PIVOT_CELL';
  return {code,cell:error.cell ?? command.cell,field:error.field ?? (destination?'cell':
    command.kind==='sheet.setTypedCell'?'content':command.formula?'formula':'value'),
    ...(error.range && {range:error.range}),...(error.anchor && {anchor:error.anchor}),
    retryable:error.retryable ?? false};
}

function typedContent(value: number | boolean | string, formula?: string) {
  if (value === null) return Object.freeze({ kind: 'blank' });
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new TypeError('XLSX cell number must be finite');
    return Object.freeze({ kind: 'number', value });
  }
  if (typeof value === 'boolean') return Object.freeze({ kind: 'boolean', value });
  if (typeof value !== 'string') throw new TypeError('XLSX cell value must be text, number, boolean, or null');
  return formula === undefined
    ? Object.freeze({ kind: 'inlineString', value: Object.freeze({ kind: 'plain', text: value }) })
    : Object.freeze({ kind: 'formulaString', value });
}

function semanticCell(workbook: Record<string, any>, sheetId: string, address: string, reference: XlsxCellReference, content: CanonicalContent, formula: XlsxFormulaEdit | undefined, previous?: Partial<XlsxWorksheetCellModel> & {formulaResultSource?:string}) {
  const {conformance,displayImages}=workbook;
  const displayImage=displayImageBinding(displayImages,formula);
  if (content.kind === 'blank' && formula === undefined && !previous?.metadata && previous?.styleIndex === undefined && !previous?.phonetic) return undefined;
  const { content: _content, formula: _formula, formulaResultSource: _formulaResultSource, displayImage:_previousDisplayImage, ...unchanged } = previous ?? {};
  return Object.freeze({
    ...unchanged,
    id: `${sheetId}:cell:${address}`,
    reference: address,
    row: reference.row,
    column: reference.column,
    storageType: content.kind === 'date' && conformance !== 'strict' ? 'n' : storageType(content),
    ...(content.kind === 'blank' ? {} : { content }),
    ...(formula === undefined ? {} : { formula }),
    ...(displayImage ? {displayImage} : {}),
    ...(formula !== undefined && content.kind !== 'blank' ? { formulaResultSource: 'edited-cache' } : {}),
  });
}

function updatePreviewCells(ast: SpreadsheetSnapshot, worksheet: Record<string, any>, sheetId: string, plans: any[], shape: Record<string, any>) {
  // New cells without a row or column style use the workbook's style 0.
  // Share the fallback within this edit instead of copying the presentation map.
  let defaultStyle: any, defaultPaint;
  const preview = ast.preview;
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map((sheet: Record<string, any>) => {
    if (sheet.id !== sheetId) return sheet;
    const rows = sheet.rows.slice();
    const newRows = [];
    for (const [index, updates] of Map.groupBy(plans,plan => plan.reference.row)) {
      const offset = rowOffset(rows,index);
      const prior = rows[offset]?.index === index ? rows[offset] : undefined;
      const items = new Map<string, Record<string, any>>((prior?.cells ?? []).map((cell: Record<string, unknown>) => [cell.ref,cell]));
      for (const { address, reference, content, formula, nextSemantic } of updates) {
        const previous = items.get(address);
        if (!nextSemantic) { items.delete(address); continue; }
        const rich = nextSemantic.metadata?.richValue;
        const picture = rich?.localImage ?? nextSemantic.displayImage?.picture;
        const raw = xlsxNumberFormatSource({ content }, ast.sharedStrings);
        const baseValue = raw ?? previewValue(content);
        const value = nextSemantic.displayImage?.issue==='missing-id' ? '#REF!' :
          rich ? rich.displayText ?? fallbackText(rich) ?? baseValue : baseValue;
        const { cellImage:_oldImage, dataType: _previousType, richText: _previousRich, textKind: _previousKind, temporal: _previousTemporal, ...old } = (previous ?? {});
        const style = worksheet.cellPresentations.get(address)?.resolvedStyle
          ?? (defaultStyle ??= resolveXlsxStyle(ast.textResources?.styles, ast.textResources?.theme, 0));
        const date = content.kind === 'date' ? xlsxCellDisplayPresentation(content,style.numberFormat?.code,xlsxCalendarSystem(ast.workbook)) : undefined;
        const edited = {
          ...old, ref: address, row: reference.row, column: reference.column, value,
          ...(style?.cellControl?{cellControl:{...style.cellControl,checked:content.kind==='boolean'?content.value:null}}:{}),
          ...(picture ? {cellImage:{resourceId:picture.partPath,partPath:picture.partPath,
            relationshipId:picture.relationshipId,alt:picture.alt??'',
            ...(nextSemantic.displayImage?.picture && {displayMode:nextSemantic.displayImage.mode})}} : {}),
          ...previewTextDetails(nextSemantic, ast.sharedStrings, worksheet.phoneticProperties, ast.textResources),
          style: (old as Record<string, any>).style ?? (style === defaultStyle ? defaultPaint ??= Object.freeze(previewCellStyle(style)) : previewCellStyle(style)),
          ...(rich ? { dataType: previewDataType(rich, sheet.showDataTypeIcons ?? true) } : {}),
          ...(date ? { temporal:date.temporal,value:date.displayValue } : {}),
          rawValue: content.kind==='blank' ? undefined : rawPreviewValue(content),
          ...(formula?.text ? { formula: formula.text, formulaBarValue: `=${formula.text}` } : { formula: undefined, formulaBarValue: String(value ?? '') }),
        };
        items.set(address,!rich && raw !== undefined && style.numberFormat.code !== 'General'
          ? applyXlsxNumberFormatToPreviewCell(edited, raw, style.numberFormat.code, xlsxCalendarSystem(ast.workbook), style)
          : edited);
      }
      const row = Object.freeze({ ...prior,index,
        cells: Object.freeze([...items.values()].sort((left: Record<string, any>,right: Record<string, any>) => left.column-right.column)) });
      if (prior) rows[offset] = row;
      else if (items.size) newRows.push(row);
    }
    if (newRows.length) {
      for (const row of newRows) rows.push(row);
      rows.sort((a: Record<string, any>,b: Record<string, any>) => a.index-b.index);
    }
    const present = shape && new Set(shape.rows.map((row: Record<string, any>)=>row.index));
    return Object.freeze({ ...sheet,
      ...(shape && {maxRow: Math.max(shape.maxRow,shape.rows.at(-1)?.index ?? 0),maxColumn:shape.maxColumn}),
      rows: Object.freeze(present ? rows.filter((row: Record<string, any>)=>row.cells.length || present.has(row.index)) : rows) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function previewValue(content: CanonicalContent) {
  if (content.kind === 'date') return content.iso;
  if (content.kind === 'boolean') return content.value ? 'TRUE' : 'FALSE';
  if (content.kind === 'inlineString') return content.value?.text ?? '';
  if (content.kind === 'error') return content.code;
  if (content.kind === 'blank') return '';
  return content.kind === 'sharedString' ? '' : content.value;
}

function rawPreviewValue(content: CanonicalContent) {
  if (content.kind === 'blank') return '';
  if (content.kind === 'inlineString') return content.value?.text ?? '';
  if (content.kind === 'date') return content.iso;
  if (content.kind === 'boolean') return content.value ? '1' : '0';
  if (content.kind === 'error') return content.code;
  return content.kind === 'sharedString' ? '' : String(content.value);
}

type CanonicalContent=ReturnType<typeof canonicalXlsxCellContent>;
const storageTypes:Record<CanonicalContent['kind'],XlsxCellStorageType>={
  inlineString:'inlineStr', boolean:'b', sharedString:'s', error:'e', formulaString:'str', date:'d',blank:'n',number:'n',
};
function storageType(content: CanonicalContent) {
  return storageTypes[content.kind];
}

function sameCell(left: XlsxWorksheetCellModel|undefined, right: ReturnType<typeof semanticCell>, editKind: string) {
  if (right?.content?.kind === 'date' && left?.storageType !== right.storageType) return false;
  const before = left?.formula;
  const after = right?.formula;
  if (before?.kind === 'normal' && after?.kind === 'normal') {
    if (!sameNormalFormula(before, after)) return false;
    // Entering the current formula again does not discard its existing cache.
    if (editKind === 'sheet.setCell' && right?.content === undefined) return true;
  } else if (!isDeepStrictEqual(before, after)) return false;
  return sameCellContent(left?.content, right?.content);
}

function sameNormalFormula(before: Extract<NonNullable<XlsxWorksheetCellModel['formula']>,{kind:'normal'}>, after: Extract<XlsxFormulaEdit,{kind:'normal'}>) {
  const text = xlsxStoredFormulaText(after.text);
  return xlsxStoredFormulaText(before.text) === text
    && (before.preserveSpace ?? false) === (after.preserveSpace === true || /^\s|\s$/u.test(text))
    && (before.calculateCell ?? false) === (after.calculateCell ?? false)
    && (before.assignsValueToName ?? false) === (after.assignsValueToName ?? false);
}

function sameCellContent(before?:XlsxCellContentModel,after?:CanonicalContent) {
  if (before?.kind==='number' && after?.kind==='number') return before.value===after.value;
  function simpleInline(content?:XlsxCellContentModel|CanonicalContent) {
    if(content?.kind!=='inlineString' || content.value.kind!=='plain' ||
      content.value.phoneticRuns?.length || content.value.phoneticProperties)return;
    return content.value;
  }
  const oldText=simpleInline(before),newText=simpleInline(after);
  if(oldText && newText) {
    return oldText.text===newText.text
      && (oldText.preserveSpace===true || /^\s|\s$/u.test(oldText.text))
        === (newText.preserveSpace===true || /^\s|\s$/u.test(newText.text));
  }
  return isDeepStrictEqual(before, after);
}

function cellReference(row: number, column: number) {
  let value = column;
  let letters = '';
  while (value > 0) {
    value -= 1;
    letters = String.fromCharCode(65 + (value % 26)) + letters;
    value = Math.floor(value / 26);
  }
  const address = `${letters}${row}`;
  parseXlsxCellReference(address);
  return address;
}

function noChange(ast: SpreadsheetSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}
