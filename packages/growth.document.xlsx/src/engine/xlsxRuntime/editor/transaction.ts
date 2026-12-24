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
import type { StructuralChange } from '../ast/structuralChange.js';
import { isList } from '../spreadsheet/array.js';
import type { ControlCell } from '../spreadsheet/commandProtocol.js';
import type { SingleEdit, BatchEdit, SpreadsheetEdit } from './commands.js';
import type { SpreadsheetSnapshot, BoundWorksheet, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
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
import { handlesSpillCommand, prepareXlsxSpillCommand } from '../spreadsheet/dynamicSpillCommands.js';
import { assertXlsxArrayWriteRange, sharedFormulaChangeCells } from '../spreadsheet/formulaGroupEditor.js';
import { assertWorkbookProtection } from '../spreadsheet/protection.js';
import { workbookIsFinal } from '../ast/protectionView.js';
import { readXlsxRtdFeed } from '../spreadsheet/realTimeFeed.js';
import { editXlsxSourceParts } from './sourceTransaction.js';
import { matchesKind, xlsxSourceEdit } from './sourceCommands.js';
import { applyCalculationMutation, applyXlsxWorkbookAstCommand, assertCellDestination, scalarFailure } from './workbook.js';
import { synchronizeSharedStringCounts } from '../spreadsheet/sharedStrings.js';

type ValidationTarget = {sheet:string;cell:string;clear?:boolean;originalRules?:readonly import('../spreadsheet/spreadsheetTypes.js').XlsxDataValidationModel[]};
export type { StructuralChange } from '../ast/structuralChange.js';
export type TransactionOptions = import('./workbook.js').EditOptions & import('../ast/pagedWorkbook.js').RecalculationOptions &
    NonNullable<Parameters<typeof bindXlsxSourceChanges>[3]> & {
  maxPromotionCells?: number;
  authorize?: (kind:string)=>boolean;
  cellLocator?:Parameters<typeof checkCellConditions>[3];
  authorizeUnlock?: (ast:SpreadsheetSnapshot,command:SingleEdit)=>boolean;
  replaying?:boolean;
};
type OneContext = {
  filePath:string;
  options:TransactionOptions;
  calculateFeed:(ast:SpreadsheetSnapshot,reader:ReturnType<typeof readXlsxRtdFeed>)=>ReturnType<typeof recalculateXlsxAst>;
  allocateObjectIdentity?:()=>string;
};
export type TransactionContext = OneContext & {
  validationGeneration:number;
  collectValidation?:boolean;
  replaying?:boolean;
  planValidation?:boolean;
};
export type Change = {
  changed:boolean;
  changedParts?:readonly string[];
  changedNodeIds?:readonly string[];
  structuralChanges?:readonly StructuralChange[];
  validationTargets?:readonly ValidationTarget[];
  calculations?:readonly object[];
  metrics?:object;
  inverse?:object;
  formCell?:boolean;
  scalarReplacement?:boolean;
  calculationFinished?:boolean;
};
export type EditState = {
  ast:SpreadsheetSnapshot;
  sourceEntries:ReadonlyMap<string,Uint8Array>;
  handles?:import('./handles.js').CellHandles;
  recentCell?:import('../spreadsheet/calculationTypes.js').CalculationOptions['recentCell'];
};
function stageSourceEdit(working: EditState, filePath: string, options: Parameters<typeof bindXlsxSourceChanges>[3],
  apply: Parameters<typeof editXlsxSourceParts>[2], allocateObjectIdentity?: () => string) {
  let changedParts: readonly string[] = [];
  const draft = editXlsxSourceParts(working.ast.source.xmlParts, working.sourceEntries, entries => {
    bindXlsxDomainEdits(entries, working.ast, options);
    const previous = snapshotXlsxPartState(entries);
    apply(entries);
    synchronizeGridBranches(working.ast.source.xmlParts,entries,previous);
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
  const change = applyCalculationMutation(ast, { kind:'workbook.setCalculation', calculationCompleted });
  return { ...change, changedParts: change.changed ? [ast.source.workbookPart] : [] };
}

function describeLocalInput(command: SingleEdit) {
  const linked=matchesKind(command,'workbook.refreshLinkedWorkbook','workbook.replaceLinkedWorkbook');
  if (!linked && command.kind!=='workbook.importDelimitedSheet' && !(command.kind==='sheet.setRange'&&command.queryRefresh)) return;
  const query=command.kind==='sheet.setRange'&&command.queryRefresh;
  const hash=createHash('sha256');
  if (!linked) {
    const rows=command.values;
    if (!isList(rows)) return;
    if (command.expectedColumns!==undefined &&
      (!Number.isSafeInteger(command.expectedColumns) || command.expectedColumns<1 ||
        rows.some(row=>!isList(row) || row.length!==command.expectedColumns)))
      throw Object.assign(new Error('导入数据列数已改变'),{code:'XLSX_SOURCE_COLUMNS'});
    hash.update(JSON.stringify(query?[query.fields,...rows]:rows));
  } else {
    if (typeof command.base64!=='string') return;
    if (command.base64.length>Math.ceil(20*1024*1024/3)*4) throw new RangeError('The source workbook must be at most 20 MiB');
    hash.update(command.base64,'base64');
  }
  const version=hash.digest('hex');
  const expected=query?query.sourceSha256:command.sourceSha256;
  if (expected!==undefined && expected!==version)
    throw Object.assign(new Error('本地来源已变更'),{code:'XLSX_SOURCE_CHANGED'});
  if (linked) return Object.freeze({kind:command.kind,version,part:command.part});
  const rows=command.values;
  return Object.freeze({kind:command.kind,version,
    ...(query && {part:query.part,connectionId:query.connectionId}),
    rows:rows.length, columns:rows.reduce((max,row)=>Math.max(max,row?.length??0),0),
    types:Object.freeze([...new Set(rows.flatMap(row=>row.map(v=>v===null?'blank':typeof v)))])});
}

function targetSheetId(command:SingleEdit) {
  if ('sheetId' in command && typeof command.sheetId==='string') return command.sheetId;
  if ('sheet' in command && typeof command.sheet==='string') return command.sheet;
  return undefined;
}

// Availability queries may describe only part of a prospective write.
export type GridProbe = {
  kind:string;sheet?:string;sheetId?:string;cell?:string;formula?:{kind:string;text?:string};
  content?:{kind:string;value?:object|string|number|boolean};
  value?:import('../spreadsheet/spreadsheetTypes.js').XlsxCellValue;richTextEdits?:object;
};
export function gridExpansionPlan(ast: SpreadsheetSnapshot, command: GridProbe) {
  if(!ast.paged)return [];
  const {kind,formula,content,cell}=command;
  const key=command.sheetId ?? command.sheet;
  const target=key ? ast.worksheets.get(key) : undefined;
  const pages=target?.pages;
  if(['workbook.setCalculation','workbook.recalculate','sheet.recalculate'].includes(kind))return [];
  if(kind==='sheet.setCell' || kind==='sheet.setTypedCell' || kind==='sheet.setRange'){
    const row=formula && cell ? parseXlsxCellReference(cell).row : undefined;
    const rich=content?.value && typeof content.value==='object' && 'kind' in content.value && content.value.kind==='rich';
    if(!pages || (!pages.filter || kind==='sheet.setCell' && typeof command.value==='number' && !formula) && !command.richTextEdits &&
      (!formula || formula.kind==='normal' && typeof formula.text==='string' && row!==undefined &&
        (rowExpression(formula.text,row)||terminalExpression(formula.text,row))) &&
      (kind!=='sheet.setTypedCell'||content && ['blank','boolean','inlineString','number'].includes(content.kind) && !rich))return [];
  }
  if (pages && independentPages(ast) && !pages.filter && !pages.terminal &&
      ['sheet.insertRows','sheet.sortRange','sheet.setAutoFilterColumn'].includes(kind))return [];
  if (pages && independentPages(ast) && kind==='sheet.setAutoFilterColumn')return [];
  if(!pages && target && ['sheet.setRangeStyle','sheet.setViewState','sheet.setComment','sheet.setRowProperties',
      'sheet.setColumnProperties','sheet.setHyperlink','sheet.deleteHyperlink'].includes(kind))return [];
  const pagedSheets=[...ast.worksheets.values()].filter(s=>s.pages);
  const localStructure=['sheet.insertRows','sheet.deleteRows','sheet.insertColumns','sheet.deleteColumns',
    'sheet.sortRange','sheet.setAutoFilterColumn'].includes(kind);
  if(!pages && target && localStructure && pagedSheets.every(s=>!s.pages?.formulas)
      && !ast.workbook.definedNames?.length && !ast.metadataCatalog) return [];
  return pages && ['sheet.setRangeStyle','sheet.setRowProperties','sheet.setColumnProperties',
    'sheet.setComment','sheet.setViewState','sheet.setHyperlink','sheet.deleteHyperlink'].includes(kind)
    ? [target] : pagedSheets;
}

function prepareGrid(working: EditState, command: SingleEdit, filePath: string, options: TransactionOptions) {
  const {ast}=working;
  const selected=gridExpansionPlan(ast, matchesKind(command,'sheet.setCell','sheet.setTypedCell','sheet.setRange')
    ? command : {kind:command.kind,...optionalField('sheetId', targetSheetId(command))});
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
    if(!sheet.pages) throw new Error('Missing XLSX paged worksheet '+sheet.id);
    parts.set(path,sheet.pages.modified ? promotePagePart(path,sheet.pages,options.signal) : readXlsxXmlPart(path,draft.entries));
    changed.add(path);
  }
  const next=bindXlsxSourceChanges(ast,{...draft,xmlParts:parts,changedParts:[...changed]},filePath,selected.length===pagedSheets.length ? {...options,paged:false} : options);
  return {...working,ast:next,sourceEntries:draft.entries};
}

// A PivotTable owns its result range. A worksheet AutoFilter would hide
// rows independently of the report, including after a pivot refresh.
function checkFilterDestination(ast: SpreadsheetSnapshot, input: SingleEdit) {
  if (!matchesKind(input,'sheet.setAutoFilter','sheet.setAutoFilterColumn','sheet.filterRange')) return;
  const id = input.sheetId;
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
function sourceCellTargets(ast: SpreadsheetSnapshot, input: SingleEdit) {
  const targets: ValidationTarget[] = [];
  const append = (sheet: BoundWorksheet, point: Parameters<typeof assertCellDestination>[2], cell: string, clear = false) => {
    assertCellDestination(ast, sheet, point, cell);
    targets.push({sheet:sheet.id, cell, clear});
  };
  if (!matchesKind(input,'sheet.setCell','sheet.setTypedCell','sheet.setRange','sheet.setSharedString','sheet.setCellCheckbox'))
    throw new TypeError('Expected XLSX cell command');
  const id = 'sheetId' in input ? input.sheetId : input.sheet;
  const owner = ast.worksheets.get(id) ?? [...ast.worksheets.values()].find(sheet=>'sheet' in input && sheet.name===input.sheet);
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

function scalarReplacement(result: Change) {
  return !!result.structuralChanges?.length && result.structuralChanges.every(({kind,before,after}) =>
    kind === 'replace' && before && after &&
    !(typeof before === 'object' && ('formula' in before && before.formula || 'formulaMembership' in before && before.formulaMembership)) &&
    !(typeof after === 'object' && 'formula' in after && after.formula));
}

// A control host is staged before its typed return value. Resolve both the
// AST and the already-materialized preview against that value. Range lists
// are synchronized once, after any dependent formulas have been recalculated.
function bindFormReturn(ast: SpreadsheetSnapshot) {
  const worksheets=new Map(ast.worksheets);
  bindXlsxControlState(ast,worksheets,{deferInputRanges:true});
  const {preview}=ast;
  const sheets=preview.workbook.sheets.map(sheet=>{
    const model=worksheets.get(sheet.id);
    if(!model?.drawings || model===ast.worksheets.get(sheet.id) || !sheet.drawings?.length)return sheet;
    const controls=new Map(model.drawings.filter(d=>d.control).map(d=>[d.id,d.control]));
    const drawings=sheet.drawings.map(drawing=>{
      const control=drawing.control && controls.get(drawing.id);
      return control && drawing.control ? Object.freeze({...drawing,control:Object.freeze({...control,label:drawing.control.label})}) : drawing;
    });
    return Object.freeze({...sheet,drawings:Object.freeze(drawings)});
  });
  const workbook=Object.freeze({...preview.workbook,sheets:Object.freeze(sheets)});
  return Object.freeze({...ast,worksheets,preview:Object.freeze({...preview,workbook})});
}

function isSpillEdit(command:SingleEdit):command is Extract<SingleEdit,{kind:import('../spreadsheet/dynamicSpillCommands.js').SpillCommand['kind']}> {
  return handlesSpillCommand(command.kind);
}

function applyOne(working: EditState, input: SingleEdit, context: OneContext): EditState & {result:Change} {
  const { filePath, options, calculateFeed, allocateObjectIdentity } = context;
  if (input.kind==='sheet.setRange' && input.queryRefresh!==undefined)input=projectQueryRefresh(working.ast,{...input,queryRefresh:input.queryRefresh});
  if (input.kind==='sheet.setRange' && input.delimitedTarget!==undefined) {
    checkDelimitedTarget(delimitedTarget(working.ast,{sheetId:input.sheet,startCell:input.startCell,
      rowCount:input.values.length,columnCount:input.values[0]?.length??0}),input.delimitedTarget,'import');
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
    } else assertWorkbookProtection(working.ast, entries, {...input}, options.authorizeUnlock?.(working.ast,input) === true);
  } catch (error) {
    if (error instanceof Error && Object.isExtensible(error) && (!('code' in error) || error.code==null)) Object.assign(error,{code:'XLSX_PROTECTED'});
    throw error;
  }
  assertGridBranchEdit(working.ast,input.kind==='sheet.setRange' ? input
    : matchesKind(input,'sheet.moveRange','sheet.moveCell','sheet.copyRange','sheet.copyCell') ? input
    : {kind:input.kind,...optionalField('sheetId', targetSheetId(input)),...optionalField('cell', 'cell' in input && typeof input.cell==='string' ? input.cell : undefined)});
  if (!options.replaying && matchesKind(input,'sheet.setCell','sheet.setTypedCell','sheet.editFormulaGroup')) {
    const formula = 'formula' in input ? input.formula : undefined;
    const text = typeof formula === 'string' ? formula : formula?.text;
    if (typeof text === 'string' && (text.length || typeof formula === 'string' || formula?.kind === 'normal')) {
      const diagnosis = diagnoseXlsxFormula(text);
      if (!diagnosis.valid) {
        const {message, offset, endOffset} = diagnosis.diagnostics[0] ?? {message:"Invalid XLSX formula"};
        throw Object.assign(new SyntaxError(message),{code:'XLSX_FORMULA_SYNTAX',field:'formula',offset,endOffset});
      }
    }
  }
  let protectedGroupEntries: ReturnType<typeof xlsxArchiveView> | undefined;
  if(matchesKind(input,'sheet.setCell','sheet.setTypedCell','sheet.setSharedString','sheet.setRichValue','sheet.insertCellImage','sheet.setCellCheckbox','sheet.setRange')) assertXlsxArrayWriteRange(working.ast,input,cell=>assertWorkbookProtection(working.ast,
    protectedGroupEntries??=xlsxArchiveView(working.sourceEntries,working.ast.source.xmlParts),{kind:'sheet.setTypedCell',sheetId:targetSheetId(input),cell}));
  if (matchesKind(input,'sheet.copyCell','sheet.copyRange') && input.paste === 'values') {
    const bounds=sheetRange(input.kind==='sheet.copyCell' ? input.sourceCell : input.range);
    if (!bounds) throw new Error('Invalid XLSX paste range');
    assertXlsxPasteValues(working.ast,input.sourceSheetId,bounds,options.formulaEnvironment);
  }
  if (input.kind === 'sheet.moveCell' || input.kind === 'sheet.copyCell' && !['formats','validation'].includes(input.paste)) {
    const sheet = working.ast.worksheets.get(input.destinationSheetId);
    const {row,column} = parseXlsxCellReference(input.destinationCell);
    const merge = sheet && mergedRangeCoveringCell(sheet,row,column);
    if (merge && merge.topLeftCell !== input.destinationCell) {
      throw new Error(`目标 ${input.destinationCell} 属于合并区域 ${merge.reference}。请选择左上格或完整合并区域。`);
    }
  }
  const { command, mutation, confirmed } = isSpillEdit(input)
    ? prepareXlsxSpillCommand(working.ast, input)
    : {command:input,mutation:false,confirmed:false};
  if (confirmed) return { ...working, result: mergeChangeResults(command, []) };
  if (command.kind === 'workbook.captureRtd') {
    const reader = readXlsxRtdFeed(command.payload);
    const result = calculateFeed(working.ast, reader);
    return { ...working, ast: result.ast, result };
  }
  if (command.kind === 'workbook.recalculate' || command.kind === 'sheet.recalculate') {
    const sheetId = command.kind === 'sheet.recalculate' ? command.sheetId : undefined;
    if (command.kind === 'sheet.recalculate' && !working.ast.worksheets.has(command.sheetId)) throw new Error('找不到工作表');
    const result = recalculateXlsxAst(working.ast, omitUndefined({ sheetId, recentCell: working.recentCell,
      visibleCell: visibleFormulaCell(working.ast, command) }), options);
    // A sheet pass may read foreign precedents, but only the requested
    // sheet has fresh caches. calcCompleted is workbook-wide.
    if (sheetId && working.ast.workbook.calculation?.mode === 'manual' &&
        working.ast.workbook.calculation.calculationCompleted === false && result.calculationFinished) {
      const sheets = Object.freeze([...new Set([...(working.ast.localManualSheets ?? []), sheetId])]);
      return { ...working, ast:{...result.ast,localManualSheets:sheets},result };
    }
    if (!sheetId && working.ast.workbook.calculation?.mode === 'manual' && result.calculationFinished) {
      const completion = updateCalculationCompletion(result.ast,true);
      return { ...working, ast:resetManualPass(completion.ast), result:{ ...mergeChangeResults(command,[result,completion]),calculationFinished:true } };
    }
    if (!sheetId && working.ast.workbook.calculation?.mode === 'manual' && !result.calculationFinished) {
      return {...working,ast:{...result.ast,localManualPass:true},result};
    }
    return { ...working, ast: result.ast, result };
  }
  const native: (Change & {ast:SpreadsheetSnapshot}) | undefined = applyXlsxWorkbookAstCommand(working.ast, command, { ...options, allocateObjectIdentity });
  if (native) {
    const changedParts = native.changed ? planWorkbookParts(working.ast, native.ast, command.kind) : Object.freeze([]);
    if(command.kind==='sheet.createPivotTable'&&command.querySource){
      const definition=native.ast.gridEdits.at(-1);
      const sheetId=command.sheetId;
      if(!sheetId || definition?.kind!=='sheet.addPivotDefinition')throw Error('未能定位新的查询透视表。');
      const update=stageSourceEdit({...working,ast:native.ast},filePath,options,
        entries=>layoutQueryOutput(entries,native.ast,sheetId,definition.location,true),allocateObjectIdentity);
      if(update.changedParts.length){
        const result=Object.freeze({...native,changedParts:Object.freeze([...new Set([...changedParts,...update.changedParts])])});
        return {...working,ast:update.ast,sourceEntries:update.sourceEntries,result};
      }
    }
    if (command.kind==='sheet.setRange' && command.queryRefresh?.nextSpec!==undefined) {
      const refresh={...command.queryRefresh,nextSpec:command.queryRefresh.nextSpec};
      const update=stageSourceEdit({...working,ast:native.ast},filePath,options,
        entries=>updateLocalQuerySteps(entries,refresh,
          native.ast.workbook.advancedData.queryTables?.find(q=>q.partPath===refresh.part)?.sourcePart),allocateObjectIdentity);
      if (update.changedParts.length) {
        const nodeId='xlsx:query-table:'+encodeURIComponent(command.queryRefresh.part);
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
  } : mutation && matchesKind(command,'sheet.setCell','sheet.setTypedCell') ? {
    nodeId: `xlsx:cell:${targetSheetId(command)}:${command.cell}`, property: 'spillFormula',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command, options),
  } : xlsxSourceEdit(command, options.formulaEnvironment?.documentPath ?? filePath, working.ast, options.formulaEnvironment, options);
  if (!sourceEdit) throw Object.assign(new Error('XLSX does not support edit command ' + command.kind),{code:'XLSX_UNSUPPORTED_COMMAND'});

  const grid = matchesKind(input,'sheet.setCell','sheet.setTypedCell','sheet.setRange');
  const targets = shared ?? (grid ? sourceCellTargets(working.ast, input) : undefined);
  let linkedSource:ReturnType<typeof import('../spreadsheet/linkedWorkbookEditor.js').editLinkedWorkbook> | undefined;
  let formCell:ControlCell | undefined;
  const apply = sourceEdit.form ? (entries: Map<string, Uint8Array>)=>sourceEdit.apply(entries,(cell: ControlCell)=>{formCell=cell;})
    : command.kind==='workbook.refreshLinkedWorkbook' ? (entries: Map<string, Uint8Array>) => {
    if ('linked' in sourceEdit && sourceEdit.linked) linkedSource=sourceEdit.apply(entries);
  } : command.kind==='sheet.addTable'&&command.localQuery ? (entries: Map<string, Uint8Array>)=>{
    sourceEdit.apply(entries);
    if (!command.range) throw new TypeError('Missing query range');
    layoutQueryOutput(entries,working.ast,command.sheetId,command.range);
  } : grid && working.ast.sharedStrings.length ? (entries: Map<string, Uint8Array>) => {
    sourceEdit.apply(entries);
    synchronizeSharedStringCounts(entries);
  } : sourceEdit.apply;
  let { ast, sourceEntries, changedParts } = stageSourceEdit(working, filePath, options, apply, allocateObjectIdentity);
  // The linked cell belongs to the same user command as the control. Use
  // the ordinary typed write so the actual calculation pass decides whether
  // to retain the workbook settings and the original dependency chain.
  let cellChange: Change | undefined;
  if(formCell) {
    const write=applyOne({...working,ast,sourceEntries},formCell,context);
    ast=bindFormReturn(write.ast);
    sourceEntries=write.sourceEntries;
    cellChange=write.result;
    changedParts=Object.freeze([...new Set([...changedParts,...cellChange.changedParts??[]])].sort());
  }
  if (changedParts.length && matchesKind(command,'sheet.insertCells', 'sheet.deleteCells') && ast.workbook.calculation?.mode !== 'manual') {
    const calculated = recalculateXlsxAst(ast, { automatic: true }, options);
    ast = calculated.ast;
    changedParts = Object.freeze([...new Set([...changedParts, ...calculated.changedParts])].sort());
  }
  if (linkedSource) {
    const references:[string,string][]=[];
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
  if(changed && matchesKind(input,'sheet.deleteFormControl','sheet.setFormControlLink','sheet.setFormControlValue','sheet.setFormControlProperties')) {
    const previous=working.ast.worksheets.get(input.sheetId)?.drawings??[];
    const before=new Map(previous.map(d=>[d.control?.id,d.control]));
    for(const {control} of ast.worksheets.get(input.sheetId)?.drawings??[]) {
      if(control?.kind!=='radio'||control.id===input.controlId)continue;
      const old=before.get(control.id);
      if(old?.checked!==control.checked || old?.linkedCell!==control.linkedCell ||
          old?.groupControlId!==control.groupControlId || old?.radioIndex!==control.radioIndex || old?.radioLinkId!==control.radioLinkId)
        nodes.push('xlsx:worksheet:'+input.sheetId+':control:'+control.id);
    }
  }
  const result = Object.freeze({
    changed, changedParts,
    ...(targets && changed ? {validationTargets:targets} : {}),
    ...(cellChange?.changed && formCell ? {formCell:true, scalarReplacement:scalarReplacement(cellChange), validationTargets:[{sheet:formCell.sheetId,cell:formCell.cell}]} : {}),
    changedNodeIds: Object.freeze([...nodes,...(cellChange?.changedNodeIds??[])]),
    structuralChanges: Object.freeze([...nodes.map(nodeId => Object.freeze({ kind: 'property', nodeId, ...optionalField('property', property) })),
      ...(cellChange?.structuralChanges??[])]),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
  return { ...working, ast, sourceEntries, result };
}

export type TransactionResult = Extract<ReturnType<typeof runTransaction>,{working:EditState}>;
export function applyXlsxTransaction(initial: EditState, command: SpreadsheetEdit, context:TransactionContext & {collectValidation:true}):Pick<TransactionResult,'validationIssues'>;
export function applyXlsxTransaction(initial: EditState, command: SpreadsheetEdit, context:TransactionContext & {collectValidation?:false}):TransactionResult;
export function applyXlsxTransaction(initial: EditState, command: SpreadsheetEdit, context:TransactionContext) {
  return runTransaction(initial,command,context);
}

function runTransaction(initial: EditState, command: SpreadsheetEdit, { filePath, options, validationGeneration, calculateFeed, allocateObjectIdentity, collectValidation, replaying, planValidation }: TransactionContext) {
  if (command.kind === 'document.batch') checkXlsxProtocol(command);
  requireArrayFormulas(initial.ast);
  const mergeReview: NonNullable<TransactionOptions['mergeReview']> = [];
  // A late observation can be rebased through one semantic operation without
  // re-running volatile formulas or changing the reviewed candidate.
  let handleStep:SingleEdit|undefined, handleSteps = 0;
  options=omitUndefined({...options,replaying,mergeReview:planValidation ? mergeReview : undefined});
  options.signal?.throwIfAborted();
  if (!replaying && command.kind === 'document.batch') checkCellConditions(initial.ast,command,initial.handles ?? new Map<string, { sheetId: string; cell: string; }>(),options.cellLocator);
  const commands = command.kind === 'document.batch' ? [...validateDocumentBatch(command)] : [command];
  const approval = command.validationApproval;
  if (approval !== undefined && (!approval || approval.generation !== validationGeneration
      || approval.command !== validationFingerprint(command))) {
    throw new Error('The spreadsheet changed before the data validation warning was accepted');
  }
  let working = initial;
  const results: Change[] = [];
  const imports: NonNullable<ReturnType<typeof describeLocalInput>>[] = [];
  const references: (readonly [string,string])[] = [];
  const validationTargets = new Map<string,ValidationTarget>();
  const addValidation = (item: ValidationTarget, initialRules = false) => {
    const model = working.ast.worksheets.get(item.sheet) ?? [...working.ast.worksheets.values()].find(sheet => sheet.name === item.sheet);
    if (!model) return;
    const key = model.id + '!' + item.cell;
    if (item.clear) { validationTargets.delete(key); return; }
    if (initialRules || !validationTargets.has(key)) validationTargets.set(key,{...item,sheet:model.id});
  };
  let recalculateWorkbook = false;
  let manualEdits = false;
  let resumedAutomatic = false;
  const retiredDefinedNames = new Set<string>();
  const directNodes: string[] = [];
  let flushed = false;
  // Scalar writes can share a calculation pass. Before any operation which
  // can observe values, publish results only to the candidate, never history.
  function flushCalculations(checkpoint: boolean) {
    if (!recalculateWorkbook && !references.length && !manualEdits) return;
    if (working.ast.workbook.calculation?.mode === 'manual') {
      if (manualEdits && [...working.ast.worksheets.values()].some(sheet=>sheet.cells.some(cell=>cell.formula))) {
        const completion = updateCalculationCompletion(working.ast,false);
        working = { ...working, ast:resetManualPass(completion.ast) };
        results.push(completion);
      }
    } else if (recalculateWorkbook || references.length) {
      // Only keep the prior graph for pure scalar replacements. Insertions,
      // erasures, definitions, groups, source edits and structural batches rebind.
      const scalarOnly = !checkpoint && !flushed && !recalculateWorkbook && commands.every((item,index) => {
        const change = results[index];
        if (!change) return false;
        if (change.formCell) return commands.length === 1 && change.scalarReplacement;
        return matchesKind(item,'sheet.setCell','sheet.setTypedCell','sheet.setRange')
          && (!change.changed || scalarReplacement(change));
      });
      const result = recalculateXlsxAst(working.ast, { ...(recalculateWorkbook ? { automatic:true } : { references }),
        ...(scalarOnly ? {previousScalarAst:initial.ast} : {}),
        ...optionalField('recentCell', working.recentCell), ...optionalField('visibleCell', visibleFormulaCell(working.ast, command)),
        ...(retiredDefinedNames.size ? { retiredDefinedNames } : {}) }, options);
      working = { ...working, ast: result.ast };
      results.push(result);
      if (resumedAutomatic && result.calculationFinished) {
        const completion = updateCalculationCompletion(working.ast,true);
        working = { ...working, ast:resetManualPass(completion.ast) };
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
    if(!nested) throw new TypeError('Missing XLSX command');
    const wasManual = working.ast.workbook.calculation?.mode === 'manual';
    let precedingReferences = references.length;
    let recalculateAll = false;
    let outcome: Change;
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
      if (!replaying) checkCellConditions(working.ast,nested,working.handles ?? new Map<string, { sheetId: string; cell: string; }>(),commandIndex===0?options.cellLocator:undefined);
      if (readPolicy==='current') {
        // A filter can inherit a range from an earlier command. Pivot and
        // consolidation sources can belong to sheets other than the target.
        const areas=nested.kind==='sheet.createPivotTable' && nested.querySource ? [] :
          nested.kind==='sheet.consolidateRanges' ? nested.sources?.filter((source: Record<string, unknown>)=>source?.snapshot===undefined) :
          [{ sheetId:nested.kind==='sheet.createPivotTable' ? nested.sourceSheetId : targetSheetId(nested),
            range:('range' in nested ? nested.range : undefined) ?? ('reference' in nested ? nested.reference : undefined) ?? (nested.kind==='sheet.setAutoFilterColumn'
              ? working.ast.worksheets.get(nested.sheetId)?.autoFilter?.reference : undefined) }];
        for (const area of areas ?? []) {
          if (typeof area?.range==='string' && typeof area.sheetId==='string') {
            const bounds=sheetRange(area.range);
            if (!bounds) throw new Error('Invalid XLSX paste range');
            assertXlsxPasteValues(working.ast,area.sheetId,bounds,options.formulaEnvironment);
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
        const plan=planInPlaceSubtotal(working.ast,nested,options.formulaEnvironment ?? {});
        if (plan.commands.length+commands.length-1>1_000) throw RangeError('分类汇总操作过多，请缩小选区。');
        commands.splice(commandIndex,1,...plan.commands);
        commandIndex--;
        continue;
      }
      const handles = working.handles;
      const sheetSpanChange = matchesKind(nested,'workbook.moveSheet','workbook.copySheet','workbook.importWorksheet','workbook.addSheet')
        && hasXlsxSheetSpans(working.ast);
      const applied = applyOne(working, nested, { filePath, options, calculateFeed, ...optionalField('allocateObjectIdentity', allocateObjectIdentity) });
      working=applied;
      outcome=applied.result;
      if (sheetSpanChange && outcome.changed) recalculateAll = true;
      if (planValidation && outcome.changed) { handleStep=nested; handleSteps++; }
      if (handles?.size && outcome.changed) working.handles = advanceHandles(handles,nested,working.ast);
    } catch (error) {
      if (error && typeof error === 'object' && Object.isExtensible(error) && !('name' in error && error.name==='AbortError')) {
        const code = ('code' in error ? error.code : undefined) ??
          (error instanceof RangeError || error instanceof TypeError ? 'XLSX_INVALID_ARGUMENT' : 'XLSX_COMMAND_FAILED');
        if (matchesKind(nested,'sheet.setCell','sheet.setTypedCell') && typeof code==='string'
          && ['XLSX_INVALID_ARGUMENT','XLSX_MERGED_CELL','XLSX_PIVOT_CELL'].includes(code))
          Object.assign(error,scalarFailure(Object.assign(error,{code}),nested));
        Object.assign(error,{
          code,commandIndex,commandKind:nested.kind,
          sheetId: ('sheetId' in error ? error.sheetId : undefined) ?? targetSheetId(nested),
          cell: ('cell' in error ? error.cell : undefined) ?? ('cell' in nested ? nested.cell : 'startCell' in nested ? nested.startCell : undefined),
        });
      }
      throw error;
    }
    if (nested.kind==='workbook.setCalculation' && outcome.changed)
      working.ast=resetManualPass(working.ast);
    const { mode, calculationCompleted } = working.ast.workbook.calculation ?? {};
    if (command.revisionIdentity) for (const node of outcome.changedNodeIds ?? []) directNodes.push(node);
    results.push(outcome);
    if (outcome.changed) {
      for (const item of outcome.validationTargets ?? []) addValidation(item);
      for (const item of xlsxTransferValidationTargets(initial.ast,nested)) addValidation(item,true);
    }
    if (matchesKind(nested,'sheet.moveCell','sheet.moveRange','sheet.copyRange') && outcome.changed) {
      recalculateAll = true;
      working.recentCell = [nested.destinationSheetId, nested.destinationCell];
    }
    if (outcome.changed && (nested.kind==='workbook.setProperties' && nested.dateSystem!==undefined ||
        nested.kind==='document.setConformance')) recalculateAll=true;
    if (outcome.changed && nested.kind==='workbook.setCalculation'
        && (nested.iterate!==undefined || nested.iterationCount!==undefined || nested.iterationDelta!==undefined)) recalculateAll=true;
    // FORMULATEXT depends on the effective protection state as well as
    // the referenced formula. Do not leave a visible result in its cache.
    if (outcome.changed && (nested.kind === 'sheet.setProtection' ||
        nested.kind === 'sheet.setRangeStyle' && (nested.style?.protection || nested.replace) &&
        working.ast.worksheets.get(nested.sheetId)?.protection?.sheet)) recalculateAll = true;
    // A rich value edit can change the visible fields while leaving the
    // scalar cache untouched. Invalidate readers of the cell either way.
    if (outcome.changed && (nested.kind === 'sheet.setRichValue' || nested.kind === 'sheet.insertCellImage' || nested.kind === 'sheet.setCellCheckbox')) {
      if (nested.kind==='sheet.setCellCheckbox' && !nested.remove) addValidation({sheet:nested.sheetId,cell:nested.cell});
      working.recentCell = [nested.sheetId,nested.cell];
      references.push(working.recentCell);
    }
    if (outcome.changed && matchesKind(nested,'workbook.moveDefinedNameScope','workbook.renameDefinedName','workbook.deleteDefinedName'))
      retiredDefinedNames.add(nested.name.toLocaleLowerCase('und'));
    if (outcome.changed && matchesKind(nested,'sheet.manageStructuredTable','sheet.sortRange','sheet.setPivotGroupCollapsed','sheet.filterPivotField',
      'sheet.setPivotCalculation','sheet.setPivotOptions','sheet.refreshPivotCache','sheet.revisePivotFields','sheet.filterPivotSlicer','sheet.filterPivotTimeline',
      'sheet.createPivotTable','sheet.applyWhatIfScenario','sheet.applyGoalSeek','sheet.editFormulaGroup','workbook.upsertDefinedName',
      'workbook.moveDefinedNameScope','workbook.renameDefinedName','workbook.deleteDefinedName')
      && !String('name' in nested ? nested.name ?? '' : '').toLowerCase().startsWith('_xlnm.')) recalculateAll = true;
    if (outcome.changed && (['sheet.setAutoFilterColumn','sheet.setAutoFilter','sheet.filterRange'].includes(nested.kind)
      || nested.kind==='sheet.setRowProperties' && 'hidden' in nested
      || outcome.structuralChanges?.some(c=>c.property==='hidden'))) recalculateAll=true;
    // CELL metadata and INFO("numfile") can change without any scalar edit.
    const structureChanged = matchesKind(nested,'workbook.addSheet','workbook.moveSheet','workbook.renameSheet',
      'workbook.copySheet','workbook.importWorksheet');
    const cellMetadataChanged = nested.kind === 'sheet.setColumnProperties' && 'width' in nested ||
      nested.kind === 'sheet.setRangeStyle' && (nested.replace || nested.style?.numberFormat !== undefined
        || nested.style?.alignment || nested.style?.protection);
    if (outcome.changed && (structureChanged || cellMetadataChanged)) {
      const affected = structureChanged ? /\b(?:SHEETS?|SHEETSNAME|FORMULATEXT|INFO|CELL)\s*\(/iu : /\bCELL\s*\(/iu;
      for(const sheet of working.ast.worksheets.values()) {
        if (sheet.pages) continue;
        for (const cell of sheet.cells) {
          if (cell.formula?.text && affected.test(cell.formula.text)) references.push([sheet.id,cell.reference]);
        }
      }
    }
    if (outcome.changed && matchesKind(nested,'workbook.deleteSheet', 'sheet.mergeCells','sheet.unmergeCells','sheet.insertRows', 'sheet.deleteRows',
      'sheet.insertColumns', 'sheet.deleteColumns', 'sheet.moveRows', 'sheet.moveColumns', 'sheet.setOutline')) {
      recalculateAll = true;
    }
    if (outcome.changed && nested.kind === 'sheet.copyCell'
        && ['all','formulas','values'].includes(nested.paste)) {
      working.recentCell = [nested.destinationSheetId,nested.destinationCell];
      references.push(working.recentCell);
    }
    if (outcome.formCell || matchesKind(nested,'sheet.setCell', 'sheet.setRange', 'sheet.setTypedCell', 'sheet.setSharedString', 'sheet.autoSumSelection', 'sheet.mergeCells', 'sheet.unmergeCells', 'sheet.textToColumns', 'sheet.removeDuplicates', 'sheet.appendRecord', 'sheet.categorizedSubtotal', 'sheet.consolidateRanges', 'sheet.createPivotTable')) {
      for (const nodeId of outcome.changedNodeIds ?? []) {
        const split = nodeId.lastIndexOf(':');
        if (nodeId.startsWith('xlsx:cell:')) {
          working.recentCell = [nodeId.slice('xlsx:cell:'.length, split), nodeId.slice(split + 1)];
          references.push(working.recentCell);
        }
      }
    }
    if (mode === 'manual') {
      if (nested.kind === 'workbook.recalculate' && outcome.calculationFinished) manualEdits = false;
      else if (recalculateAll || references.length > precedingReferences
        || outcome.changed && matchesKind(nested,'sheet.insertCells','sheet.deleteCells')) manualEdits = true;
    } else if (wasManual && (manualEdits || calculationCompleted === false)) {
      recalculateAll = true;
      resumedAutomatic = mode === 'auto';
    }
    // Every paged formula is row-local arithmetic. Whole-row moves change
    // addresses together and a visibility change cannot affect arithmetic.
    if (working.ast.paged && matchesKind(nested,'sheet.insertRows','sheet.sortRange','sheet.setAutoFilterColumn'))
      recalculateAll=false;
    recalculateWorkbook ||= recalculateAll;
  }
  flushCalculations(false);
  const validationIssues = [...mergeReview,...inspectXlsxDataValidationInputs(working.ast,validationTargets.values(),options)];
  if (collectValidation) return { validationIssues };
  const confirmation = validationIssues.find(issue => issue.severity === 'stop') ?? (approval ? undefined : validationIssues[0]);
  if (confirmation && !planValidation) {
    const defaults = { stop: 'XLSX data validation rejected the input', warning: 'XLSX data validation warning', information: 'XLSX data validation information' };
    throw Object.assign(new Error([('title' in confirmation && confirmation.title) || (confirmation.severity==='stop' ? defaults.stop : confirmation.severity==='warning' ? defaults.warning : defaults.information), 'message' in confirmation ? confirmation.message : undefined, confirmation.cell].filter(Boolean).join(' · ')),
      {code:'XLSX_VALIDATION',severity:confirmation.severity,cell:confirmation.cell,sheetId:'sheetId' in confirmation ? confirmation.sheetId : confirmation.sheet});
  }
  const updates=working.ast!==initial.ast && changedXlsxFormControls(initial.ast,working.ast);
  if (updates && updates.length) {
    const {changedParts,...next}=stageSourceEdit(working,filePath,options,entries=>{
      for (const update of updates) editXlsxCheckbox(entries,update,true);
    },allocateObjectIdentity);
    if (changedParts.length) {
      working={...working,...next};
      const nodes=updates.map((item)=>'xlsx:worksheet:'+item.sheetId+':control:'+item.controlId);
      results.push({changed:true,changedParts,changedNodeIds:nodes,
        structuralChanges:nodes.map((nodeId)=>Object.freeze({kind:'property',nodeId,property:'control'}))});
    }
  }
  // A batch observes its final source range, and all cache/report writes
  // belong to the same AST transaction and undo entry as the cell change.
  const pivots=working.ast!==initial.ast&&changedLocalPivots(initial.ast,working.ast);
  if(pivots && pivots.length){
    for(const update of pivots){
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
  if(charts && charts.length){
    const {changedParts,...next}=stageSourceEdit(working,filePath,options,entries=>{
      for(const chart of charts)updateLinkedChartCaches(entries,chart);
    },allocateObjectIdentity);
    if(changedParts.length){
      working={...working,...next};
      const nodes=charts.map((item)=>'xlsx:'+item.drawingId);
      results.push({changed:true,changedParts,changedNodeIds:nodes,
        structuralChanges:nodes.map((nodeId)=>Object.freeze({kind:'property',nodeId,property:'chartCaches'}))});
    }
  }
  let result: Change & {changedParts:readonly string[];imports?:readonly NonNullable<ReturnType<typeof describeLocalInput>>[];referenceChanges?:ReturnType<typeof referenceChanges>} = mergeChangeResults(command,results);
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

function isBatchKind(kind:string) { return kind==='document.batch'; }
export function validateDocumentBatch(command: BatchEdit):readonly SingleEdit[] {
  if (!isList(command.commands)) throw new TypeError('Document batch commands must be an array');
  if (command.commands.length === 0) throw new RangeError('Document batch commands must not be empty');
  if (command.commands.length > 1_000) throw new RangeError('Document batch cannot contain more than 1,000 commands');
  for (const [index, nested] of command.commands.entries()) {
    if (!nested || typeof nested !== 'object' || isList(nested) || typeof nested.kind !== 'string') {
      throw new TypeError(`Document batch command ${index} must be an edit command object`);
    }
    if (isBatchKind(nested.kind)) throw new TypeError('Nested document batches are not supported');
    if (nested.kind === 'document.removeDigitalSignatures') throw new TypeError('Digital signature removal must be an explicit standalone command');
  }
  return command.commands;
}

function mergeChangeResults(command: SpreadsheetEdit, results: readonly Change[]) {
  const changed = results.filter((result) => result.changed);
  if (changed.length === 0) return Object.freeze({ changed: false, changedParts: Object.freeze([]) });
  const unique = <T>(values: readonly T[]) => Object.freeze([...new Set(values)]);
  return Object.freeze({
    changed: true,
    changedParts: unique(changed.flatMap(({ changedParts = [] }) => changedParts)),
    ...(results.some(change => change.metrics) ? { calculations: Object.freeze(results.flatMap(change =>
      change.metrics ? [change.metrics] : [])) } : {}),
    changedNodeIds: unique(changed.flatMap(({ changedNodeIds = [] }) => changedNodeIds)),
    structuralChanges: Object.freeze(changed.flatMap(({ structuralChanges = [] }) => structuralChanges)),
    ...optionalField('inverse', command.kind === 'document.batch'
      ? Object.freeze({ kind: 'document.batch', commands: Object.freeze(changed.map(({ inverse }) => inverse).reverse()) })
      : changed[0]?.inverse),
  });
}

export function validationFingerprint({ validationApproval, revisionIdentity, ...command }: SpreadsheetEdit) {
  return JSON.stringify(command);
}
