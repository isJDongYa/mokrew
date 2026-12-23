import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxWorkbookSheetModel, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { requireArrayFormulas } from '../spreadsheet/missingArray.js';
import { assertGridBranchEdit } from '../ast/worksheetBranches.js';
import { hasXlsxSheetSpans } from '../spreadsheet/formulaReferences.js';
import { promotePagePart } from './promotePages.js';
import { readXlsxXmlPart } from '../parser/xmlPart.js';
import { independentPages } from '../ast/pagedWorkbook.js';
import { rowExpression, terminalExpression } from '../spreadsheet/gridSource.js';
import { createHash } from 'node:crypto';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { diagnoseXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { referenceChanges } from '../ast/referenceOwners.js';
import { assertXlsxPasteValues } from '../ast/foreignClipboard.js';
import { planInPlaceSubtotal } from '../ast/inPlaceSubtotal.js';
import { updateLocalQuerySteps } from '../spreadsheet/workbookResourceEditor.js';
import { layoutQueryOutput, queryOutputClear } from '../ast/queryOutput.js';
import { projectQueryRefresh } from '../ast/queryRefresh.js';
import { delimitedTarget,checkDelimitedTarget } from '../ast/delimitedTarget.js';
import { assertXlsxOwnership } from './ownership.js';
import { checkXlsxProtocol, commandReadPolicy } from '../ast/contract.js';
import { advanceHandles, checkCellConditions } from './handles.js';
import { recalculateXlsxAst } from '../ast/calculation.js';
import { mergedRangeCoveringCell } from '../ast/mergedRanges.js';
import { inspectXlsxDataValidationInputs, xlsxTransferValidationTargets } from '../ast/validationView.js';
import { retainXlsxFilterVisibility } from '../ast/worksheetFilters.js';
import { xlsxArchiveView } from '../opc/archiveView.js';
import { planWorkbookParts } from './partPlan.js';
import { diffXlsxPartState, snapshotXlsxPartState, xlsxPartDrafts } from '../opc/partTrees.js';
import { bindXlsxDomainEdits, synchronizeGridBranches } from '../opc/workbookPartEdits.js';
import { refreshPythonBindings } from '../spreadsheet/pythonBindings.js';
import { bindXlsxSourceChanges } from '../parser/workbook.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { applyXlsxCommand } from '../spreadsheet/commandProtocol.js';
import { bindXlsxControlState, changedXlsxFormControls } from '../ast/formControlLinks.js';
import { changedLocalPivots, applyLocalPivotUpdate } from '../ast/pivotLocalRefresh.js';
import { changedChartSources } from '../ast/chartSources.js';
import { updateLinkedChartCaches } from '../spreadsheet/spreadsheetDrawingEditor.js';
import { editXlsxCheckbox } from '../spreadsheet/worksheetFormControls.js';
import { appendXlsxCompoundRevision } from '../spreadsheet/compoundRevision.js';
import { prepareXlsxSpillCommand } from '../spreadsheet/dynamicSpillCommands.js';
import { assertXlsxArrayWriteRange, sharedFormulaChangeCells } from '../spreadsheet/formulaGroupEditor.js';
import { assertWorkbookProtection } from '../spreadsheet/protection.js';
import { workbookIsFinal } from '../ast/protectionView.js';
import { readXlsxRtdFeed } from '../spreadsheet/realTimeFeed.js';
import { editXlsxSourceParts } from './sourceTransaction.js';
import { xlsxSourceEdit } from './sourceCommands.js';
import { applyXlsxWorkbookAstCommand, assertCellDestination, scalarFailure } from './workbook.js';
import { synchronizeSharedStringCounts } from '../spreadsheet/sharedStrings.js';

function stageSourceEdit(working: Record<string, any>, filePath: string, options: Record<string, any>, apply: (...args: any[]) => any, allocateObjectIdentity?: any) {
  let changedParts!: ReturnType<typeof diffXlsxPartState>;
  const draft = editXlsxSourceParts(working.ast.source.xmlParts, working.sourceEntries, entries => {
    bindXlsxDomainEdits(entries, working.ast, options);
    const previous = snapshotXlsxPartState(entries);
    apply(entries);
    synchronizeGridBranches(working.ast.source.xmlParts,entries,previous as Parameters<typeof synchronizeGridBranches>[2]);
    changedParts = diffXlsxPartState(previous, entries);
  }, allocateObjectIdentity);
  if (!changedParts.length) return { ...working, changedParts };
  // The command may undo a pending domain edit and reproduce the original
  // XML. Rebind changes since both the source snapshot and the projected AST.
  const affected = [...new Set([...draft.changedParts, ...changedParts])];
  const ast = retainXlsxFilterVisibility(working.ast, bindXlsxSourceChanges(working.ast, { ...draft, changedParts: affected }, filePath, options));
  return { ...working, ast, sourceEntries: draft.entries, changedParts };
}
function visibleFormulaCell(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  const location = command.formulaViewport;
  if (typeof location?.reference !== 'string' || !ast.worksheets.has(location.sheetId)) return undefined;
  const reference = parseXlsxCellReference(location.reference);
  return { sheetId: location.sheetId, reference: formatXlsxCellReference(reference) };
}

function resetManualPass(ast: SpreadsheetSnapshot) {
  if (!ast.localManualPass && !ast.localManualSheets) return ast;
  const { localManualPass, localManualSheets, ...rest } = ast;
  return rest;
}

function updateCalculationCompletion(ast: SpreadsheetSnapshot, calculationCompleted: boolean) {
  const change = applyXlsxWorkbookAstCommand(ast, { kind:'workbook.setCalculation', calculationCompleted });
  return { ...change, changedParts: change!.changed ? [ast.source.workbookPart] : [] };
}

function describeLocalInput(command: SpreadsheetEdit) {
  const query=command.kind==='sheet.setRange'&&command.queryRefresh;
  const delimited=command.kind==='workbook.importDelimitedSheet'||!!query;
  if (!delimited && !['workbook.refreshLinkedWorkbook','workbook.replaceLinkedWorkbook'].includes(command.kind!)) return;
  const rows=command.values;
  if (delimited && !Array.isArray(rows) || !delimited && typeof command.base64!=='string') return;
  if (delimited && command.expectedColumns!==undefined &&
    (!Number.isSafeInteger(command.expectedColumns) || command.expectedColumns<1 ||
      rows.some((row: unknown)=>!Array.isArray(row) || row.length!==command.expectedColumns)))
    throw Object.assign(new Error('导入数据列数已改变'),{code:'XLSX_SOURCE_COLUMNS'});
  const hash=createHash('sha256');
  if (delimited) hash.update(JSON.stringify(query?[query.fields,...rows]:rows));
  else {
    if (command.base64.length>Math.ceil(20*1024*1024/3)*4) throw new RangeError('The source workbook must be at most 20 MiB');
    hash.update(command.base64,'base64');
  }
  const version=hash.digest('hex');
  const expected=query?query.sourceSha256:command.sourceSha256;
  if (expected!==undefined && expected!==version)
    throw Object.assign(new Error('本地来源已变更'),{code:'XLSX_SOURCE_CHANGED'});
  return Object.freeze({kind:command.kind,version,...(delimited ? {
    ...(query && {part:query.part,connectionId:query.connectionId}),
    rows:rows.length, columns:rows.reduce((max: any,row: any)=>Math.max(max,row?.length??0),0),
    types:Object.freeze([...new Set(rows.flatMap((row: any[])=>Array.isArray(row)?row.map(v=>v===null?'blank':typeof v):[]))])}
    : {part:command.part})});
}

export function gridExpansionPlan(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  if(!ast.paged)return [];
  const kind=command.kind;
  const target=ast.worksheets.get(command.sheetId ?? command.sheet);
  const pages=target?.pages;
  if(['workbook.setCalculation','workbook.recalculate','sheet.recalculate'].includes(kind!))return [];
  if(['sheet.setCell','sheet.setTypedCell','sheet.setRange'].includes(kind!)){
    const f=command.formula;
    const row=f && parseXlsxCellReference(command.cell).row;
    if(!pages || (!pages.filter || kind==='sheet.setCell' && typeof command.value==='number' && !f) && !command.richTextEdits &&
      (!f || f.kind==='normal' && (rowExpression(f.text,row)||terminalExpression(f.text,row))) &&
      (kind!=='sheet.setTypedCell'||['blank','boolean','inlineString','number'].includes(command.content?.kind)
        && command.content?.value?.kind!=='rich'))return [];
  }
  if (pages && independentPages(ast) && !pages.filter && !pages.terminal &&
      ['sheet.insertRows','sheet.sortRange','sheet.setAutoFilterColumn'].includes(kind!))return [];
  if (pages && independentPages(ast) && kind==='sheet.setAutoFilterColumn')return [];
  if(!pages && target && ['sheet.setRangeStyle','sheet.setViewState','sheet.setComment','sheet.setRowProperties',
      'sheet.setColumnProperties','sheet.setHyperlink','sheet.deleteHyperlink'].includes(kind!))return [];
  const pagedSheets=[...ast.worksheets.values()].filter(s=>s.pages);
  const localStructure=['sheet.insertRows','sheet.deleteRows','sheet.insertColumns','sheet.deleteColumns',
    'sheet.sortRange','sheet.setAutoFilterColumn'].includes(kind!);
  if(!pages && target && localStructure && pagedSheets.every(s=>!s.pages.formulas)
      && !ast.workbook.definedNames?.length && !ast.metadataCatalog) return [];
  return pages && ['sheet.setRangeStyle','sheet.setRowProperties','sheet.setColumnProperties',
    'sheet.setComment','sheet.setViewState','sheet.setHyperlink','sheet.deleteHyperlink'].includes(kind!)
    ? [target] : pagedSheets;
}

function prepareGrid(working: Record<string, any>, command: SpreadsheetEdit, filePath: string, options: Record<string, any>) {
  const {ast}=working;
  const selected=gridExpansionPlan(ast,command);
  if(!selected.length)return working;
  const pagedSheets=[...ast.worksheets.values()].filter(s=>s.pages);
  const cells=selected.reduce((sum,s)=>sum+s.cells.length,0);
  const limit=options.maxPromotionCells ?? 250000;
  if(cells>limit)throw Object.assign(new RangeError('Worksheet expansion exceeds the configured cell budget'),
    {code:'XLSX_GRID_NEEDS_FULL_LOAD',cells,limit,parts:selected.map(s=>s.partPath)});
  const draft=editXlsxSourceParts(ast.source.xmlParts,working.sourceEntries,entries=>bindXlsxDomainEdits(entries,ast,options));
  const parts=new Map(draft.xmlParts);
  const changed=new Set(draft.changedParts);
  for(const sheet of selected){
    options.signal?.throwIfAborted();
    const path=sheet.partPath;
    parts.set(path,sheet.pages.modified ? promotePagePart(path,sheet.pages,options.signal) : readXlsxXmlPart(path,draft.entries));
    changed.add(path);
  }
  const next=bindXlsxSourceChanges(ast,{...draft,xmlParts:parts,changedParts:[...changed]},filePath,selected.length===pagedSheets.length ? {...options,paged:false} : options);
  return {...working,ast:next,sourceEntries:draft.entries};
}

// A PivotTable owns its result range. A worksheet AutoFilter would hide
// rows independently of the report, including after a pivot refresh.
function checkFilterDestination(ast: SpreadsheetSnapshot, input: Record<string, any>) {
  if (!['sheet.setAutoFilter','sheet.setAutoFilterColumn','sheet.filterRange'].includes(input.kind)) return;
  const id = input.sheetId ?? input.sheet;
  const sheet = ast.worksheets.get(id) ?? [...ast.worksheets.values()].find(item => item.name === id);
  if (!sheet) return;
  const reference = input.kind === 'sheet.setAutoFilter' ? input.filter?.reference
    : input.kind === 'sheet.filterRange' ? input.range : input.reference ?? sheet.autoFilter?.reference;
  if (!reference) return;
  const area = parseXlsxCellRangeReference(reference);
  for (const report of ast.workbook.advancedData?.pivotTables ?? []) {
    if (report.sourcePart !== sheet.partPath || !report.location?.reference) continue;
    const pivot = parseXlsxCellRangeReference(report.location.reference);
    if (area.start.row <= pivot.end.row && area.end.row >= pivot.start.row
      && area.start.column <= pivot.end.column && area.end.column >= pivot.start.column) {
      throw Object.assign(new Error('数据透视表区域不能使用普通筛选，请使用透视字段筛选。'), {code:'XLSX_PIVOT_FILTER'});
    }
  }
}

// Formula groups and shared strings require edits to the source AST. Apply
// the same grid restrictions and publish the same per-cell changes as the
// scalar path, including targets on other sheets when explicitly requested.
function sourceCellTargets(ast: SpreadsheetSnapshot, input: Record<string, any>) {
  const targets: any[] = [];
  const append = (sheet: XlsxWorkbookSheetModel, point: any, cell: string, clear = false) => {
    assertCellDestination(ast, sheet, point, cell);
    targets.push({sheet:sheet.id, cell, clear});
  };
  const owner = ast.worksheets.get(input.sheetId ?? input.sheet)
    ?? [...ast.worksheets.values()].find(sheet=>sheet.name === input.sheet);
  if (!owner || owner.opaqueSource) throw new Error('XLSX worksheet is unavailable');
  if (input.kind === 'sheet.setRange') {
    const start = parseXlsxCellReference(input.startCell);
    for (const [r, row] of input.values.entries()) for (const [c, value] of row.entries()) {
      const point = {row:start.row+r, column:start.column+c};
      append(owner, point, formatXlsxCellReference(point), value === null);
    }
    return targets;
  }
  const location = parseXlsxCellReference(input.cell);
  const address = formatXlsxCellReference(location);
  if (input.kind !== 'sheet.setSharedString' || input.scope !== 'allReferences') append(owner, location, address);
  else {
    const source = owner.cells.find((cell: XlsxWorksheetCellModel) => cell.reference === address)?.content;
    if (source?.kind !== 'sharedString') throw new TypeError('XLSX cell must reference a shared string');
    for (const sheet of ast.worksheets.values()) {
      if (sheet.opaqueSource) throw new Error('Cannot inspect shared string references in unreadable worksheet');
      for (const cell of sheet.cells) {
        if (cell.content?.kind === 'sharedString' && cell.content.index === source.index)
          append(sheet, cell, cell.reference);
      }
    }
    if (targets.length !== ast.sharedStrings[source.index]?.referenceCount)
      throw new Error('Incomplete XLSX shared string references');
  }
  return targets;
}

function scalarReplacement(result: Record<string, any>) {
  return result.structuralChanges?.length && result.structuralChanges.every((change: Record<string, any>) =>
    change.kind === 'replace' && change.before && change.after && !change.before.formula &&
    !change.after.formula && !change.before.formulaMembership);
}

// A control host is staged before its typed return value. Resolve both the
// AST and the already-materialized preview against that value. Range lists
// are synchronized once, after any dependent formulas have been recalculated.
function bindFormReturn(ast: SpreadsheetSnapshot) {
  const worksheets=new Map(ast.worksheets);
  bindXlsxControlState(ast,worksheets,{deferInputRanges:true});
  const {preview}=ast;
  const sheets=preview.workbook.sheets.map((sheet: Record<string, any>)=>{
    const model=worksheets.get(sheet.id);
    if(model===ast.worksheets.get(sheet.id) || !sheet.drawings?.length)return sheet;
    const controls=new Map(model.drawings.filter((d: Record<string, unknown>)=>d.control).map((d: Record<string, unknown>)=>[d.id,d.control]));
    const drawings=sheet.drawings.map((drawing: Record<string, any>)=>{
      const control=drawing.control && controls.get(drawing.id);
      return control ? Object.freeze({...drawing,control:Object.freeze({...control,label:drawing.control.label})}) : drawing;
    });
    return Object.freeze({...sheet,drawings:Object.freeze(drawings)});
  });
  const workbook=Object.freeze({...preview.workbook,sheets:Object.freeze(sheets)});
  return Object.freeze({...ast,worksheets,preview:Object.freeze({...preview,workbook})});
}

function applyOne(working: Record<string, any>, input: Record<string, any>, context: Record<string, any>): any {
  const { filePath, options, calculateFeed, allocateObjectIdentity } = context;
  if (input.kind==='sheet.setRange' && input.queryRefresh!==undefined)input=projectQueryRefresh(working.ast,input as Parameters<typeof projectQueryRefresh>[1]);
  if (input.kind==='sheet.setRange' && input.delimitedTarget!==undefined) {
    checkDelimitedTarget(delimitedTarget(working.ast,{sheetId:input.sheet,startCell:input.startCell,
      rowCount:input.values.length,columnCount:input.values[0].length}),input.delimitedTarget,'import');
  }
  checkFilterDestination(working.ast,input);
  if(input.kind==='sheet.setCellCheckbox') sourceCellTargets(working.ast,input);
  const shared = input.kind === 'sheet.setSharedString' ? sourceCellTargets(working.ast, input) : undefined;
  try {
    const entries = xlsxArchiveView(working.sourceEntries, working.ast.source.xmlParts);
    if (shared) {
      for (const {sheet, cell} of shared) {
        assertWorkbookProtection(working.ast, entries, {kind:'sheet.setCell', sheet, cell});
      }
    } else if(input.kind==='sheet.setCellCheckbox' && !input.remove &&
      working.ast.worksheets.get(input.sheetId)?.cellPresentations.get(input.cell)?.resolvedStyle?.cellControl) {
      assertWorkbookProtection(working.ast,entries,{kind:'sheet.setTypedCell',sheetId:input.sheetId,cell:input.cell});
    } else assertWorkbookProtection(working.ast, entries, input, options.authorizeUnlock?.(working.ast,input) === true);
  } catch (error) {
    if (error instanceof Error && Object.isExtensible(error)) (error as Error & {code?: string}).code ??= 'XLSX_PROTECTED';
    throw error;
  }
  assertGridBranchEdit(working.ast,input as Parameters<typeof assertGridBranchEdit>[1]);
  if (!options.replaying && ['sheet.setCell','sheet.setTypedCell','sheet.editFormulaGroup'].includes(input.kind)) {
    const text = typeof input.formula === 'string' ? input.formula : input.formula?.text;
    if (typeof text === 'string' && (text.length || typeof input.formula === 'string' || input.formula?.kind === 'normal')) {
      const diagnosis = diagnoseXlsxFormula(text);
      if (!diagnosis.valid) {
        const {message, offset, endOffset} = diagnosis.diagnostics[0] as Record<string, any>;
        throw Object.assign(new SyntaxError(message),{code:'XLSX_FORMULA_SYNTAX',field:'formula',offset,endOffset});
      }
    }
  }
  let protectedGroupEntries;
  assertXlsxArrayWriteRange(working.ast,input,cell=>assertWorkbookProtection(working.ast,
    protectedGroupEntries??=xlsxArchiveView(working.sourceEntries,working.ast.source.xmlParts),{kind:'sheet.setTypedCell',sheetId:input.sheetId??input.sheet,cell}));
  if (input.paste === 'values' && ['sheet.copyCell','sheet.copyRange'].includes(input.kind))
    assertXlsxPasteValues(working.ast,input.sourceSheetId,sheetRange(input.sourceCell ?? input.range)!,options.formulaEnvironment);
  if (input.kind === 'sheet.moveCell' || input.kind === 'sheet.copyCell' && !['formats','validation'].includes(input.paste)) {
    const sheet = working.ast.worksheets.get(input.destinationSheetId);
    const {row,column} = parseXlsxCellReference(input.destinationCell);
    const merge = sheet && mergedRangeCoveringCell(sheet,row,column);
    if (merge && merge.topLeftCell !== input.destinationCell) {
      throw new Error(`目标 ${input.destinationCell} 属于合并区域 ${merge.reference}。请选择左上格或完整合并区域。`);
    }
  }
  const { command, mutation, confirmed } = prepareXlsxSpillCommand(working.ast, input);
  if (confirmed) return { ...working, result: mergeChangeResults(command, []) };
  if (command.kind === 'workbook.captureRtd') {
    const reader = readXlsxRtdFeed((command as {kind: string; [property: string]: any}).payload);
    const result = calculateFeed(working.ast, reader);
    return { ...working, ast: result.ast, result };
  }
  if (command.kind === 'workbook.recalculate' || command.kind === 'sheet.recalculate') {
    const sheetId = command.kind === 'sheet.recalculate' ? command.sheetId : undefined;
    if (command.kind === 'sheet.recalculate' && !working.ast.worksheets.has(sheetId)) throw new Error('找不到工作表');
    const result = recalculateXlsxAst(working.ast, { sheetId, recentCell: working.recentCell,
      visibleCell: visibleFormulaCell(working.ast, command) }, options);
    // A sheet pass may read foreign precedents, but only the requested
    // sheet has fresh caches. calcCompleted is workbook-wide.
    if (sheetId && working.ast.workbook.calculation?.mode === 'manual' &&
        working.ast.workbook.calculation.calculationCompleted === false && result.calculationFinished) {
      const sheets = Object.freeze([...new Set([...(working.ast.localManualSheets ?? []), sheetId])]);
      return { ...working, ast:{...result.ast,localManualSheets:sheets},result };
    }
    if (!sheetId && working.ast.workbook.calculation?.mode === 'manual' && result.calculationFinished) {
      const completion = updateCalculationCompletion(result.ast,true);
      return { ...working, ast:resetManualPass((completion as Record<string, any>).ast), result:{ ...mergeChangeResults(command,[result,completion]),calculationFinished:true } };
    }
    if (!sheetId && working.ast.workbook.calculation?.mode === 'manual' && !result.calculationFinished) {
      return {...working,ast:{...result.ast,localManualPass:true},result};
    }
    return { ...working, ast: result.ast, result };
  }
  const native: Record<string, any> = applyXlsxWorkbookAstCommand(working.ast, command, { ...options, allocateObjectIdentity })!;
  if (native) {
    const changedParts = native.changed ? planWorkbookParts(working.ast, native.ast, command.kind as string) : Object.freeze([]);
    if(command.kind==='sheet.createPivotTable'&&(command as {kind: string; [property: string]: any}).querySource){
      const definition=native.ast.gridEdits.at(-1);
      if(definition?.kind!=='sheet.addPivotDefinition')throw Error('未能定位新的查询透视表。');
      const update: Record<string, any>=stageSourceEdit({...working,ast:native.ast},filePath,options,
        entries=>layoutQueryOutput(entries,native.ast,command.sheetId,definition.location,true),allocateObjectIdentity);
      if(update.changedParts.length){
        const result=Object.freeze({...native,changedParts:Object.freeze([...new Set([...changedParts,...update.changedParts])])});
        return {...working,ast:update.ast,sourceEntries:update.sourceEntries,result};
      }
    }
    if (command.kind==='sheet.setRange' && (command as {kind: string; [property: string]: any}).queryRefresh?.nextSpec!==undefined) {
      const update: Record<string, any>=stageSourceEdit({...working,ast:native.ast},filePath,options,
        entries=>updateLocalQuerySteps(entries,(command as {kind: string; [property: string]: any}).queryRefresh,
          native.ast.workbook.advancedData.queryTables.find((q: Record<string, unknown>)=>q.partPath===(command as {kind: string; [property: string]: any}).queryRefresh.part)?.sourcePart),allocateObjectIdentity);
      if (update.changedParts.length) {
        const nodeId='xlsx:query-table:'+encodeURIComponent((command as {kind: string; [property: string]: any}).queryRefresh.part);
        const result=Object.freeze({...native,changed:true,
          changedParts:Object.freeze([...new Set([...changedParts,...update.changedParts])]),
          changedNodeIds:Object.freeze([...(native.changedNodeIds??[]),nodeId]),
          structuralChanges:Object.freeze([...(native.structuralChanges??[]),{kind:'property',nodeId,property:'localSpec'}]),
          inverse:native.inverse??Object.freeze({kind:'xlsx.internal.restore',commandKind:command.kind})});
        return {...working,ast:update.ast,sourceEntries:update.sourceEntries,result};
      }
    }
    return { ...working, ast: native.ast, result: Object.freeze({ ...native, changedParts }) };
  }
  const sourceEdit = command.kind === 'document.removeDigitalSignatures' ? {
    nodeId: 'xlsx:workbook:signatures', property: 'signatures',
    apply: (entries: Map<string, Uint8Array>) => removeOoxmlDigitalSignatures(entries, undefined, xlsxPartDrafts(entries)),
  } : mutation ? {
    nodeId: `xlsx:cell:${command.sheetId}:${command.cell}`, property: 'spillFormula',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command, options),
  } : xlsxSourceEdit(command, options.formulaEnvironment?.documentPath ?? filePath, working.ast, options.formulaEnvironment, options);
  if (!sourceEdit) throw Object.assign(new Error('XLSX does not support edit command ' + command.kind),{code:'XLSX_UNSUPPORTED_COMMAND'});

  const grid = ['sheet.setCell','sheet.setTypedCell','sheet.setRange'].includes(input.kind);
  const targets = shared ?? (grid ? sourceCellTargets(working.ast, input) : undefined);
  let linkedSource, formCell;
  const apply = sourceEdit.form ? (entries: OoxmlArchiveEntries)=>sourceEdit.apply(entries,(cell: unknown)=>{formCell=cell;})
    : command.kind==='workbook.refreshLinkedWorkbook' ? (entries: Map<string, Uint8Array>) => {
    linkedSource=sourceEdit.apply(entries);
  } : command.kind==='sheet.addTable'&&(command as {kind: string; [property: string]: any}).localQuery ? (entries: Map<string, Uint8Array>)=>{
    sourceEdit.apply(entries);
    layoutQueryOutput(entries,working.ast,command.sheetId,(command as {kind: string; [property: string]: any}).range);
  } : grid && working.ast.sharedStrings.length ? (entries: Map<string, Uint8Array>) => {
    sourceEdit.apply(entries);
    synchronizeSharedStringCounts(entries);
  } : sourceEdit.apply;
  let { ast, sourceEntries, changedParts } = stageSourceEdit(working, filePath, options, apply, allocateObjectIdentity) as Record<string, any>;
  // The linked cell belongs to the same user command as the control. Use
  // the ordinary typed write so the actual calculation pass decides whether
  // to retain the workbook settings and the original dependency chain.
  let cellChange;
  if(formCell) {
    const write=applyOne({...working,ast,sourceEntries},formCell,context);
    ast=bindFormReturn(write.ast);
    sourceEntries=write.sourceEntries;
    cellChange=write.result;
    changedParts=Object.freeze([...new Set([...changedParts,...cellChange.changedParts])].sort());
  }
  if (changedParts.length && ['sheet.insertCells', 'sheet.deleteCells'].includes(command.kind!) && ast.workbook.calculation?.mode !== 'manual') {
    const calculated = recalculateXlsxAst(ast, { automatic: true }, options);
    ast = calculated.ast;
    changedParts = Object.freeze([...new Set([...changedParts, ...calculated.changedParts])].sort());
  }
  if (linkedSource) {
    const references=[];
    for (const sheet of ast.worksheets.values()) for (const cell of sheet.cells) {
      if (cell.formula?.text?.includes('['+linkedSource.index+']')) references.push([sheet.id,cell.reference]);
    }
    if (references.length) {
      const calculated=recalculateXlsxAst(ast,{references},{...options,linkedSource});
      ast=calculated.ast;
      changedParts=Object.freeze([...new Set([...changedParts,...calculated.changedParts])].sort());
    }
  }
  const { nodeId, property } = sourceEdit;
  const changed = changedParts.length > 0;
  const changedCells=changed && targets?.length ? sharedFormulaChangeCells(working.ast,ast,targets) : targets;
  const nodes = changed ? changedCells?.map(({sheet,cell}) => 'xlsx:cell:' + sheet + ':' + cell) ?? [nodeId] : [];
  if(changed && ['sheet.deleteFormControl','sheet.setFormControlLink','sheet.setFormControlValue','sheet.setFormControlProperties'].includes(input.kind)) {
    const previous=working.ast.worksheets.get(input.sheetId)?.drawings??[];
    const before=new Map(previous.map((d: Record<string, any>)=>[d.control?.id,d.control]));
    for(const {control} of ast.worksheets.get(input.sheetId)?.drawings??[]) {
      if(control?.kind!=='radio'||control.id===input.controlId)continue;
      const old=before.get(control.id) as Record<string, any>;
      if(old?.checked!==control.checked || old?.linkedCell!==control.linkedCell ||
          old?.groupControlId!==control.groupControlId || old?.radioIndex!==control.radioIndex || old?.radioLinkId!==control.radioLinkId)
        nodes.push('xlsx:worksheet:'+input.sheetId+':control:'+control.id);
    }
  }
  const result = Object.freeze({
    changed, changedParts,
    ...(targets && changed ? {validationTargets:targets} : {}),
    ...(cellChange?.changed ? {formCell:true, scalarReplacement:scalarReplacement(cellChange), validationTargets:[{sheet:formCell!.sheetId,cell:formCell!.cell}]} : {}),
    changedNodeIds: Object.freeze([...nodes,...(cellChange?.changedNodeIds??[])]),
    structuralChanges: Object.freeze([...nodes.map(nodeId => Object.freeze({ kind: 'property', nodeId, property })),
      ...(cellChange?.structuralChanges??[])]),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
  return { ...working, ast, sourceEntries, result };
}

export function applyXlsxTransaction(initial: Record<string, any>, command: SpreadsheetEdit, { filePath, options, validationGeneration, calculateFeed, allocateObjectIdentity, collectValidation, replaying, planValidation }: Record<string, any>) {
  if (command.kind === 'document.batch') checkXlsxProtocol(command);
  requireArrayFormulas(initial.ast);
  const mergeReview: any[] = [];
  // A late observation can be rebased through one semantic operation without
  // re-running volatile formulas or changing the reviewed candidate.
  let handleStep, handleSteps = 0;
  options={...options,replaying,mergeReview:planValidation ? mergeReview : undefined};
  options.signal?.throwIfAborted();
  if (!replaying && command.kind === 'document.batch') checkCellConditions(initial.ast,command as Parameters<typeof checkCellConditions>[1],initial.handles ?? new Map(),options.cellLocator);
  const commands = command.kind === 'document.batch' ? [...validateDocumentBatch(command)] : [command];
  const approval = command.validationApproval;
  if (approval !== undefined && (!approval || approval.generation !== validationGeneration
      || approval.command !== validationFingerprint(command))) {
    throw new Error('The spreadsheet changed before the data validation warning was accepted');
  }
  let working = initial;
  const results: any[] = [];
  const imports = [];
  const references: any[] = [];
  const validationTargets = new Map();
  const addValidation = (item: Record<string, any>, initialRules = false) => {
    const model = working.ast.worksheets.get(item.sheet) ?? [...working.ast.worksheets.values()].find(sheet => sheet.name === item.sheet);
    if (!model) return;
    const key = model.id + '!' + item.cell;
    if (item.clear) { validationTargets.delete(key); return; }
    if (initialRules || !validationTargets.has(key)) validationTargets.set(key,{...item,sheet:model.id});
  };
  let recalculateWorkbook = false;
  let manualEdits = false;
  let resumedAutomatic = false;
  const retiredDefinedNames = new Set();
  const directNodes: any[] = [];
  let flushed = false;
  // Scalar writes can share a calculation pass. Before any operation which
  // can observe values, publish results only to the candidate, never history.
  function flushCalculations(checkpoint: boolean) {
    if (!recalculateWorkbook && !references.length && !manualEdits) return;
    if (working.ast.workbook.calculation?.mode === 'manual') {
      if (manualEdits && working.ast.worksheets.values().some((sheet: Record<string, any>)=>sheet.cells.some((cell: XlsxWorksheetCellModel)=>cell.formula))) {
        const completion = updateCalculationCompletion(working.ast,false);
        working = { ...working, ast:resetManualPass((completion as Record<string, any>).ast) };
        results.push(completion);
      }
    } else if (recalculateWorkbook || references.length) {
      // Only keep the prior graph for pure scalar replacements. Insertions,
      // erasures, definitions, groups, source edits and structural batches rebind.
      const scalarOnly = !checkpoint && !flushed && !recalculateWorkbook && commands.every((item,index) =>
        results[index].formCell ? commands.length===1 && results[index].scalarReplacement :
        ['sheet.setCell','sheet.setTypedCell','sheet.setRange'].includes(item.kind)
          && (!results[index].changed || scalarReplacement(results[index])));
      const result = recalculateXlsxAst(working.ast, { ...(recalculateWorkbook ? { automatic:true } : { references }),
        ...(scalarOnly ? {previousScalarAst:initial.ast} : {}),
        recentCell: working.recentCell, visibleCell: visibleFormulaCell(working.ast, command),
        ...(retiredDefinedNames.size ? { retiredDefinedNames } : {}) }, options);
      working = { ...working, ast: result.ast };
      results.push(result);
      if (resumedAutomatic && result.calculationFinished) {
        const completion = updateCalculationCompletion(working.ast,true);
        working = { ...working, ast:resetManualPass((completion as Record<string, any>).ast) };
        results.push(completion);
      }
    }
    flushed = true;
    recalculateWorkbook = manualEdits = resumedAutomatic = false;
    references.length = 0;
    retiredDefinedNames.clear();
  }
  for (let commandIndex=0; commandIndex<commands.length; commandIndex++) {
    let nested=commands[commandIndex];
    const wasManual = working.ast.workbook.calculation?.mode === 'manual';
    let precedingReferences = references.length;
    let recalculateAll = false;
    try {
      options.signal?.throwIfAborted();
      // Authorize before inspecting the working AST. Keep field diagnostics in
      // this step's error boundary for both single edits and batch members.
      if (options.authorize && !options.authorize(nested.kind)) throw Object.assign(new Error('XLSX action is not authorized'),{code:'XLSX_FORBIDDEN'});
      checkXlsxProtocol(nested);
      assertXlsxOwnership(working.ast,nested);
      // Bind only to a sheet added earlier in this same transaction.
      // The workbook allocates sheet IDs while it applies the preceding commands.
      if(((nested.kind==='sheet.createPivotTable' && (nested.querySource||nested.sourceTableId)) || nested.kind==='sheet.createPivotChart')
          && typeof nested.sheetId==='string'
          && nested.sheetId.startsWith('@new:')){
        const name=nested.sheetId.slice(5);
        const target=[...working.ast.worksheets.values()].find(s=>s.name===name);
        if(!target || initial.ast.worksheets.has(target.id) ||
            !commands.slice(0,commandIndex).some(c=>c.kind==='workbook.addSheet'&&c.name===name))
          throw Error('找不到本次新建的透视表工作表。');
        nested={...nested,sheetId:target.id};
      }
      if(nested.kind!=='workbook.setFinal'&&workbookIsFinal(working.ast.workbook))
        throw Object.assign(new Error('此工作簿已定稿。请先在审阅页选择“仍然编辑”。'),{code:'XLSX_FINAL'});
      const readPolicy=commandReadPolicy(nested.kind);

      if (nested.preconditions || readPolicy!=='replace') {
        flushCalculations(true);
        precedingReferences = 0;
      }
      if (!replaying) checkCellConditions(working.ast,nested,working.handles ?? new Map(),commandIndex===0?options.cellLocator:undefined);
      if (readPolicy==='current') {
        // A filter can inherit a range from an earlier command. Pivot and
        // consolidation sources can belong to sheets other than the target.
        const areas=nested.kind==='sheet.createPivotTable' && nested.querySource ? [] :
          nested.kind==='sheet.consolidateRanges' ? nested.sources?.filter((source: Record<string, unknown>)=>source?.snapshot===undefined) :
          [{ sheetId:nested.kind==='sheet.createPivotTable' ? nested.sourceSheetId : nested.sheetId,
            range:nested.range ?? nested.reference ?? (nested.kind==='sheet.setAutoFilterColumn'
              ? working.ast.worksheets.get(nested.sheetId)?.autoFilter?.reference : undefined) }];
        for (const area of areas ?? []) {
          if (typeof area?.range==='string') {
            assertXlsxPasteValues(working.ast,area.sheetId,sheetRange(area.range)!,options.formulaEnvironment);
          }
        }
      }
      const source = describeLocalInput(nested);
      if (source) imports.push(source);
      working = prepareGrid(working,nested,filePath,options);
      // Plan only after previous edits have flushed. The generated edits go
      // through the same authorization, protection, reference and handle
      // machinery as ordinary axis operations, with one history entry.
      if(nested.kind==='sheet.deleteTable'&&nested.queryRelease!==undefined){
        if(nested.tableId!==undefined)throw Error('不能同时指定普通表和查询输出。');
        const clear=queryOutputClear(working.ast,nested.sheetId,nested.queryRelease);
        // The grid clear is a normal AST command. A failed validation, denied
        // write or occupied later output rolls the complete transaction back.
        commands.splice(commandIndex+1,0,clear);
      }
      if (nested.kind==='sheet.categorizedSubtotal' && nested.inPlace===true) {
        const plan=planInPlaceSubtotal(working.ast,nested,options.formulaEnvironment);
        if (plan.commands.length+commands.length-1>1_000) throw RangeError('分类汇总操作过多，请缩小选区。');
        commands.splice(commandIndex,1,...plan.commands);
        commandIndex--;
        continue;
      }
      const handles = working.handles;
      const sheetSpanChange = ['workbook.moveSheet','workbook.copySheet','workbook.importWorksheet','workbook.addSheet'].includes(nested.kind)
        && hasXlsxSheetSpans(working.ast);
      working = applyOne(working, nested, { filePath, options, calculateFeed, allocateObjectIdentity });
      if (sheetSpanChange && working.result.changed) recalculateAll = true;
      if (planValidation && working.result.changed) { handleStep=nested; handleSteps++; }
      if (handles?.size && working.result.changed) working.handles = advanceHandles(handles,nested,working.ast);
    } catch (error) {
      if (error && typeof error === 'object' && Object.isExtensible(error) && (error as Record<string, any>).name !== 'AbortError') {
        (error as Record<string, any>).code ??= error instanceof RangeError || error instanceof TypeError ? 'XLSX_INVALID_ARGUMENT' : 'XLSX_COMMAND_FAILED';
        if (['sheet.setCell','sheet.setTypedCell'].includes(nested.kind)
          && ['XLSX_INVALID_ARGUMENT','XLSX_MERGED_CELL','XLSX_PIVOT_CELL'].includes((error as Record<string, any>).code))
          Object.assign(error,scalarFailure(error,nested));
        (error as Record<string, any>).commandIndex = commandIndex;
        (error as Record<string, any>).commandKind = nested.kind;
        (error as Record<string, any>).sheetId ??= nested.sheetId ?? nested.sheet;
        (error as Record<string, any>).cell ??= nested.cell ?? nested.startCell;
      }
      throw error;
    }
    if (nested.kind==='workbook.setCalculation' && working.result.changed)
      working.ast=resetManualPass(working.ast);
    const { mode, calculationCompleted } = working.ast.workbook.calculation ?? {};
    if (command.revisionIdentity) for (const node of working.result.changedNodeIds ?? []) directNodes.push(node);
    results.push(working.result);
    if (working.result.changed) {
      for (const item of working.result.validationTargets ?? []) addValidation(item);
      for (const item of xlsxTransferValidationTargets(initial.ast,nested)) addValidation(item,true);
    }
    if (['sheet.moveCell','sheet.moveRange','sheet.copyRange'].includes(nested.kind) && working.result.changed) {
      recalculateAll = true;
      working.recentCell = [nested.destinationSheetId, nested.destinationCell];
    }
    if (working.result.changed && (nested.kind==='workbook.setProperties' && nested.dateSystem!==undefined ||
        nested.kind==='document.setConformance')) recalculateAll=true;
    if (working.result.changed && nested.kind==='workbook.setCalculation'
        && ['iterate','iterationCount','iterationDelta'].some(field=>nested[field]!==undefined)) recalculateAll=true;
    // FORMULATEXT depends on the effective protection state as well as
    // the referenced formula. Do not leave a visible result in its cache.
    if (working.result.changed && (nested.kind === 'sheet.setProtection' ||
        nested.kind === 'sheet.setRangeStyle' && (nested.style?.protection || nested.replace) &&
        working.ast.worksheets.get(nested.sheetId)?.protection?.sheet)) recalculateAll = true;
    // A rich value edit can change the visible fields while leaving the
    // scalar cache untouched. Invalidate readers of the cell either way.
    if (working.result.changed && (nested.kind === 'sheet.setRichValue' || nested.kind === 'sheet.insertCellImage' || nested.kind === 'sheet.setCellCheckbox')) {
      if (nested.kind==='sheet.setCellCheckbox' && !nested.remove) addValidation({sheet:nested.sheetId,cell:nested.cell});
      working.recentCell = [nested.sheetId,nested.cell];
      references.push(working.recentCell);
    }
    if (working.result.changed && ['workbook.moveDefinedNameScope','workbook.renameDefinedName','workbook.deleteDefinedName'].includes(nested.kind))
      retiredDefinedNames.add(nested.name.toLocaleLowerCase('und'));
    if (working.result.changed && ['sheet.manageStructuredTable','sheet.sortRange','sheet.setPivotGroupCollapsed','sheet.filterPivotField',
      'sheet.setPivotCalculation','sheet.setPivotOptions','sheet.refreshPivotCache','sheet.revisePivotFields','sheet.filterPivotSlicer','sheet.filterPivotTimeline',
      'sheet.createPivotTable','sheet.applyWhatIfScenario','sheet.applyGoalSeek','sheet.editFormulaGroup','workbook.upsertDefinedName',
      'workbook.moveDefinedNameScope','workbook.renameDefinedName','workbook.deleteDefinedName'].includes(nested.kind)
      && !String(nested.name ?? '').toLowerCase().startsWith('_xlnm.')) recalculateAll = true;
    if (working.result.changed && (['sheet.setAutoFilterColumn','sheet.setAutoFilter','sheet.filterRange'].includes(nested.kind)
      || nested.kind==='sheet.setRowProperties' && 'hidden' in nested
      || working.result.structuralChanges?.some((c: Record<string, any>)=>c.property==='hidden'))) recalculateAll=true;
    // CELL metadata and INFO("numfile") can change without any scalar edit.
    const structureChanged = ['workbook.addSheet','workbook.moveSheet','workbook.renameSheet',
      'workbook.copySheet','workbook.importWorksheet'].includes(nested.kind);
    const cellMetadataChanged = nested.kind === 'sheet.setColumnProperties' && 'width' in nested ||
      nested.kind === 'sheet.setRangeStyle' && (nested.replace || nested.style?.numberFormat !== undefined
        || nested.style?.alignment || nested.style?.protection);
    if (working.result.changed && (structureChanged || cellMetadataChanged)) {
      const affected = structureChanged ? /\b(?:SHEETS?|SHEETSNAME|FORMULATEXT|INFO|CELL)\s*\(/iu : /\bCELL\s*\(/iu;
      for(const sheet of working.ast.worksheets.values()) {
        if (sheet.pages) continue;
        for (const cell of sheet.cells) {
          if (cell.formula?.text && affected.test(cell.formula.text)) references.push([sheet.id,cell.reference]);
        }
      }
    }
    if (working.result.changed && ['workbook.deleteSheet', 'sheet.mergeCells','sheet.unmergeCells','sheet.insertRows', 'sheet.deleteRows',
      'sheet.insertColumns', 'sheet.deleteColumns', 'sheet.moveRows', 'sheet.moveColumns', 'sheet.setOutline'].includes(nested.kind)) {
      recalculateAll = true;
    }
    if (working.result.changed && nested.kind === 'sheet.copyCell'
        && ['all','formulas','values'].includes(nested.paste)) {
      working.recentCell = [nested.destinationSheetId,nested.destinationCell];
      references.push(working.recentCell);
    }
    if (working.result.formCell || ['sheet.setCell', 'sheet.setRange', 'sheet.setTypedCell', 'sheet.setSharedString', 'sheet.autoSumSelection', 'sheet.mergeCells', 'sheet.unmergeCells', 'sheet.textToColumns', 'sheet.removeDuplicates', 'sheet.appendRecord', 'sheet.categorizedSubtotal', 'sheet.consolidateRanges', 'sheet.createPivotTable'].includes(nested.kind)) {
      for (const nodeId of working.result.changedNodeIds ?? []) {
        const split = nodeId.lastIndexOf(':');
        if (nodeId.startsWith('xlsx:cell:')) {
          working.recentCell = [nodeId.slice('xlsx:cell:'.length, split), nodeId.slice(split + 1)];
          references.push(working.recentCell);
        }
      }
    }
    if (mode === 'manual') {
      if (nested.kind === 'workbook.recalculate' && working.result.calculationFinished) manualEdits = false;
      else if (recalculateAll || references.length > precedingReferences
        || working.result.changed && ['sheet.insertCells','sheet.deleteCells'].includes(nested.kind)) manualEdits = true;
    } else if (wasManual && (manualEdits || calculationCompleted === false)) {
      recalculateAll = true;
      resumedAutomatic = mode === 'auto';
    }
    // Every paged formula is row-local arithmetic. Whole-row moves change
    // addresses together and a visibility change cannot affect arithmetic.
    if (working.ast.paged && ['sheet.insertRows','sheet.sortRange','sheet.setAutoFilterColumn'].includes(nested.kind))
      recalculateAll=false;
    recalculateWorkbook ||= recalculateAll;
  }
  flushCalculations(false);
  const validationIssues = [...mergeReview,...inspectXlsxDataValidationInputs(working.ast,validationTargets.values(),options)];
  if (collectValidation) return { validationIssues };
  const confirmation = validationIssues.find(issue => issue.severity === 'stop') ?? (approval ? undefined : validationIssues[0]);
  if (confirmation && !planValidation) {
    const defaults = { stop: 'XLSX data validation rejected the input', warning: 'XLSX data validation warning', information: 'XLSX data validation information' };
    throw Object.assign(new Error([confirmation.title || defaults[confirmation.severity as keyof typeof defaults], confirmation.message, confirmation.cell].filter(Boolean).join(' · ')),
      {code:'XLSX_VALIDATION',severity:confirmation.severity,cell:confirmation.cell,sheetId:confirmation.sheet});
  }
  const updates=working.ast!==initial.ast && changedXlsxFormControls(initial.ast,working.ast);
  if ((updates as Exclude<typeof updates, "" | false | 0>)?.length) {
    const {changedParts,...next}=stageSourceEdit(working,filePath,options,entries=>{
      for (const update of updates as Record<string, any>[]) editXlsxCheckbox(entries,update,true);
    },allocateObjectIdentity);
    if (changedParts.length) {
      working={...working,...next};
      const nodes=(updates as Exclude<typeof updates, "" | false | 0>).map((item)=>'xlsx:worksheet:'+item.sheetId+':control:'+item.controlId);
      results.push({changed:true,changedParts,changedNodeIds:nodes,
        structuralChanges:nodes.map((nodeId)=>Object.freeze({kind:'property',nodeId,property:'control'}))});
    }
  }
  // A batch observes its final source range, and all cache/report writes
  // belong to the same AST transaction and undo entry as the cell change.
  const pivots=working.ast!==initial.ast&&changedLocalPivots(initial.ast,working.ast);
  if((pivots as Exclude<typeof pivots, "" | false | 0>)?.length){
    for(const update of pivots as Exclude<typeof pivots, false>){
      const {changedParts,...next}=stageSourceEdit(working,filePath,options,entries=>
        applyLocalPivotUpdate(entries,working.ast,update),allocateObjectIdentity);
      if(!changedParts.length)continue;
      working=next;
      const nodeId='xlsx:pivot-cache:'+update.partPath;
      results.push({changed:true,changedParts,changedNodeIds:[nodeId],
        structuralChanges:[Object.freeze({kind:'property',nodeId,property:'pivotCache'})]});
      if(changedParts.some((p)=>p!==update.partPath))recalculateWorkbook=true;
    }
    flushCalculations(false);
  }
  const charts=working.ast!==initial.ast&&changedChartSources(initial.ast,working.ast);
  if((charts as Exclude<typeof charts, "" | false | 0>)?.length){
    const {changedParts,...next}=stageSourceEdit(working,filePath,options,entries=>{
      for(const chart of charts as Exclude<typeof charts, false>)updateLinkedChartCaches(entries,chart);
    },allocateObjectIdentity);
    if(changedParts.length){
      working={...working,...next};
      const nodes=(charts as Exclude<typeof charts, "" | false | 0>).map((item)=>'xlsx:'+item.drawingId);
      results.push({changed:true,changedParts,changedNodeIds:nodes,
        structuralChanges:nodes.map((nodeId)=>Object.freeze({kind:'property',nodeId,property:'chartCaches'}))});
    }
  }
  let result=mergeChangeResults(command,results);
  if(imports.length) result=Object.freeze({...result,imports:Object.freeze(imports)});
  if (result.changed && commands.some(op=>/^(?:sheet\.(?:insert|delete|move|copy|sort|merge|unmerge)|workbook\.(?:renameSheet|deleteSheet|moveSheet))/u.test(op.kind))) {
    const owners=referenceChanges(initial.ast,working.ast);
    if (owners.length) result=Object.freeze({...result,referenceChanges:owners});
  }
  if (command.kind==='document.batch' && command.revisionIdentity && result.changed
    && initial.ast.workbook.revisionHistory?.headers?.trackRevisions) {
    const { changedParts, ...next } = stageSourceEdit(working, filePath, options, entries =>
      appendXlsxCompoundRevision(entries, initial.ast, working.ast, directNodes, command.revisionIdentity));
    if (changedParts.length) {
      working = next;
      result = Object.freeze({ ...result, changedParts: Object.freeze([...new Set([...result.changedParts, ...changedParts])].sort()) });
    }
  }
  options.signal?.throwIfAborted();
  if(result.changed)working.ast=refreshPythonBindings(working.ast,commands);
  return { working,result,validationIssues,handleStep,handleSteps };
}

export function validateDocumentBatch(command: SpreadsheetEdit) {
  if (!Array.isArray(command.commands)) throw new TypeError('Document batch commands must be an array');
  if (command.commands.length === 0) throw new RangeError('Document batch commands must not be empty');
  if (command.commands.length > 1_000) throw new RangeError('Document batch cannot contain more than 1,000 commands');
  for (const [index, nested] of command.commands.entries()) {
    if (!nested || typeof nested !== 'object' || Array.isArray(nested) || typeof nested.kind !== 'string') {
      throw new TypeError(`Document batch command ${index} must be an edit command object`);
    }
    if (nested.kind === 'document.batch') throw new TypeError('Nested document batches are not supported');
    if (nested.kind === 'document.removeDigitalSignatures') throw new TypeError('Digital signature removal must be an explicit standalone command');
  }
  return command.commands;
}

function mergeChangeResults(command: SpreadsheetEdit, results: any[]) {
  const changed = results.filter((result) => result.changed);
  if (changed.length === 0) return Object.freeze({ changed: false, changedParts: Object.freeze([]) });
  const unique = (values: any[]) => Object.freeze([...new Set(values)]);
  return Object.freeze({
    changed: true,
    changedParts: unique(changed.flatMap(({ changedParts = [] }) => changedParts)),
    ...(results.some(change => change.metrics) ? { calculations: Object.freeze(results.flatMap(change =>
      change.metrics ? [change.metrics] : [])) } : {}),
    changedNodeIds: unique(changed.flatMap(({ changedNodeIds = [] }) => changedNodeIds)),
    structuralChanges: Object.freeze(changed.flatMap(({ structuralChanges = [] }) => structuralChanges)),
    inverse: command.kind === 'document.batch'
      ? Object.freeze({ kind: 'document.batch', commands: Object.freeze(changed.map(({ inverse }) => inverse).reverse()) })
      : changed[0].inverse,
  });
}

export function validationFingerprint({ validationApproval, revisionIdentity, ...command }: Record<string, any>) {
  return JSON.stringify(command);
}
