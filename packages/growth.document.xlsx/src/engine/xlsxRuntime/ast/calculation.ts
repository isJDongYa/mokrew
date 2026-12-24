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
import type { StructuralChange } from './structuralChange.js';
import type { BindingPlan, CalculationCell, CalculationSheet, FormulaValue } from '../spreadsheet/calculationTypes.js';
import type { RecalculationOptions, RecalculationSelection } from './pagedWorkbook.js';
import type { BoundWorksheet, FormulaCacheEdit, GridEdit, PreviewCell, SpreadsheetSnapshot, ToolCell, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import { lostDynamicSection, restoreDynamicBinding } from '../compatibility/source.js';
import { chartSourceRange } from '../spreadsheet/chartSourceRange.js';
import { localCubeFunctions } from '../spreadsheet/localCubeFormula.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { calculatedDisplayImage, displayImagePreview } from '../compatibility/displayImages.js';
import { independentPages, recalculatePages } from './pagedWorkbook.js';
import { cellOffset, rowOffset, inheritGroups } from './gridIndex.js';
import { createMetadataBindingPlanner } from './metadataBindings.js';
import { xlsxErrorCacheParts } from '../spreadsheet/metadataPackage.js';
import { needsXlsxDynamicUriEdit } from '../spreadsheet/formulaMetadata.js';
import { resolveRichError, XLSX_RICH_VALUE_METADATA_NAME } from '../spreadsheet/metadata.js';
import { markXlsxNodeEdited } from './workbookAst.js';
import { parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { calculateXlsxModel, requiresSpillRecalculation } from '../spreadsheet/formulaCalculation.js';
import { recalculateXlsxWhatIfTables } from './whatIfAnalysis.js';
import { applyXlsxNumberFormatToPreviewCell } from './numberFormatView.js';

type CachedResult = Extract<FormulaValue,{kind:'text'|'blank'|'number'|'boolean'|'error'}>;
type ErrorResult = Extract<CachedResult,{kind:'error'}>;
type CacheSource = NonNullable<FormulaCacheEdit['sourceCache']>;
type MutableCell = {-readonly [K in keyof XlsxWorksheetCellModel]: XlsxWorksheetCellModel[K]};
type PreviewRow = {index:number;cells:PreviewCell[]};
type ReferenceRange = ReturnType<typeof parseXlsxCellRangeReference>;

// Formula caches cover cell values, but Excel owns the native sparkline output.
// Both direct edits and recalculated dependencies can change a line or its dates.
function changedSparklineSource(ast: SpreadsheetSnapshot, references: RecalculationSelection['references'],
    formulas: ReadonlyMap<string, ReadonlyMap<string, CachedResult>>) {
  const sheets = [...ast.worksheets.values()].filter(sheet => !sheet.opaqueSource);
  if (!sheets.some(sheet => sheet.sparklines?.length)) return false;
  const sources = new Map(sheets.map(sheet => [sheet.name.toLowerCase(),sheet.id]));
  type Point = ReturnType<typeof parseXlsxCellReference>;
  const touched = new Map<string, {rows:Point[];columns:Point[]}>();
  const record = (sheetId:string, address:string) => {
    const index = touched.get(sheetId) ?? { rows:[], columns:[] };
    const point = parseXlsxCellReference(address);
    index.rows.push(point);
    index.columns.push({row:point.column, column:point.row});
    touched.set(sheetId, index);
  };
  for (const [sheetId, address] of references ?? []) record(sheetId, address);
  for (const [sheetId, updates] of formulas) for (const address of updates.keys()) record(sheetId, address);
  // Search each vector on its fixed axis without enumerating the source range.
  const order = (a:Point,b:Point) => a.row-b.row || a.column-b.column;
  for (const {rows,columns} of touched.values()) {
    rows.sort(order);
    columns.sort(order);
  }
  for (const sheet of sheets) {
    const intersects = (formula:string|undefined) => {
      if (!formula) return false;
      const range = chartSourceRange(ast.workbook,sheet.id,formula);
      if (!range) return true; // A computed name may depend on any edited cell.
      const {start,end} = range;
      const name = range.sheet?.toLowerCase();
      const source = name === undefined ? sheet.id : sources.get(name);
      const index = source && touched.get(source);
      if (!index) return false;
      const horizontal = start.row === end.row;
      if (!horizontal && start.column !== end.column) return true;
      const axis = horizontal ? index.rows : index.columns;
      const first = horizontal ? start : {row:start.column,column:start.row};
      const point = axis[cellOffset(axis,first)];
      return point?.row === first.row && point.column <= (horizontal ? end.column : end.row);
    };
    if (sheet.sparklines?.some(line => intersects(line.dataFormula)) ||
        sheet.sparklineGroups?.some(group => group.dateAxis && intersects(group.dateAxisFormula))) return true;
  }
  return false;
}

function missingCache(content:CalculationCell['content']) {
  return !content || content.kind==='blank';
}
function scalarResult(result:FormulaValue|undefined,key:string):CachedResult {
  if (result && (result.kind==='blank' || result.kind==='text' || result.kind==='number'
      || result.kind==='boolean' || result.kind==='error')) return result;
  throw new Error('Expected a calculated XLSX scalar result at '+key);
}

/** Recover modern spill errors when SpreadsheetML omitted their legacy-incompatible caches. */
export function deriveUncachedXlsxSpillErrors(ast: SpreadsheetSnapshot) {
  if (independentPages(ast) || !ast.workbook.calculation?.forceFullCalculation) return ast;
  const references: [string,string][] = [];
  const uncached = new Map<string,Set<string>>();
  for (const [sheetId, sheet] of ast.worksheets) {
    for (const cell of sheet.cells) {
      if (!cell.formula) continue;
      const missing = missingCache(cell.content);
      if (missing) {
        const cells = uncached.get(sheetId) ?? new Set<string>();
        cells.add(cell.reference);
        uncached.set(sheetId, cells);
      }
      // The target application may drop XLDAPR while retaining a t="array" anchor with
      // ANCHORARRAY dependents. The evaluator verifies both before spilling.
      if ((cell.formula.kind === 'dynamicArray' || cell.formula.kind === 'array')
          && (missing || cell.content?.kind==='error' && cell.content.code === '#SPILL!')) {
        references.push([sheetId, cell.reference]);
      }
    }
  }
  if (!references.length || !uncached.size) return ast;
  const calculation = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, {
    references, preserveUnavailable: true, skipDataTables: true,
  });
  const spills = new Map<string, Map<string,ErrorResult>>();
  for (const [sheetId, cells] of uncached) {
    const errors = new Map<string,ErrorResult>();
    for (const reference of cells) {
      const result = calculation.value(sheetId, reference);
      if (result.kind === 'error' && result.code === '#SPILL!') errors.set(reference, result);
    }
    if (errors.size) spills.set(sheetId, errors);
  }
  if (!spills.size) return ast;
  const worksheets = new Map(ast.worksheets);
  for (const [sheetId, errors] of spills) {
    const sheet = worksheets.get(sheetId);
    if (!sheet || sheet.opaqueSource) continue;
    const project = <C extends ToolCell>(cell:C): C | XlsxWorksheetCellModel => {
      const content = errors.get(cell.reference);
      if (!content) return cell;
      const updated:XlsxWorksheetCellModel = {...cell,content,formulaResultSource:'derived-on-open'};
      return Object.freeze(updated);
    };
    worksheets.set(sheetId, sheet.pages
      ? Object.freeze({ ...sheet, cells:Object.freeze(sheet.cells.map(project)) })
      : Object.freeze({ ...sheet, cells:Object.freeze(sheet.cells.map(project)) }));
  }
  const workbook = ast.preview.workbook;
  const sheets = workbook.sheets.map((sheet) => {
    const errors = spills.get(sheet.id);
    if (!errors) return sheet;
    const rows = sheet.rows.map((row) => !row.cells.some((cell) => errors.has(cell.ref)) ? row : Object.freeze({ ...row,
      cells: Object.freeze(row.cells.map((cell) => errors.has(cell.ref) ? Object.freeze({ ...cell, value: '#SPILL!',
        rawValue: '#SPILL!', occupied: true, textKind: 'error' }) : cell)),
    }));
    return Object.freeze({ ...sheet, rows: Object.freeze(rows) });
  });
  return Object.freeze({ ...ast, worksheets, preview: Object.freeze({ ...ast.preview,
    workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }),
  }) });
}

const dependencyPlans = new WeakMap<SpreadsheetSnapshot, BindingPlan>();

// Only a pending calculation of the same scalar formula can fall back to
// the original part. Replacing the formula or moving it breaks that link.
function sourceCache(key: string, cell: ToolCell, edit: FormulaCacheEdit|undefined) {
  if (!cell.formula || cell.formula.kind !== 'normal' || cell.formulaMembership ||
      cell.metadata || cell.displayImage || cell.cellMetadataIndex !== undefined ||
      cell.valueMetadataIndex !== undefined || cell.content?.kind === 'error' && cell.content.fallbackCode) return;
  if (edit) {
    const saved = edit.sourceCache;
    if (saved?.key === key && saved.formula === cell.formula && !edit.fieldError) return saved;
    return;
  }
  if (cell.formulaResultSource || !cell.content || (cell.content.kind!=='boolean' && cell.content.kind!=='error'
      && cell.content.kind!=='number' && cell.content.kind!=='formulaString')) return;
  return Object.freeze({ key, formula: cell.formula, content: cell.content, ...optionalField('storageType', cell.storageType) });
}

export function recalculateXlsxAst(ast: SpreadsheetSnapshot, selection: RecalculationSelection, options: RecalculationOptions) {
  if(independentPages(ast)) return recalculatePages(ast,selection,options);
  let plan = selection.references && selection.previousScalarAst
    ? dependencyPlans.get(selection.previousScalarAst) : undefined;
  const whatIfTables = recalculateXlsxWhatIfTables(ast,selection,options);
  const inputWorksheets = new Map<string,CalculationSheet>(ast.worksheets);
  for (const [id,outputs] of whatIfTables) {
    const sheet=ast.worksheets.get(id);
    if (!sheet) continue;
    inputWorksheets.set(id,{...sheet,cells:sheet.cells.map((cell):CalculationCell=>{
      const value=outputs.get(cell.reference);
      const content=value?.kind==='text' ? {kind:'formulaString' as const,value:value.value} : value;
      return content ? {...cell,content} : cell;
    })});
  }
  const pending = new Map<string, FormulaCacheEdit>(ast.formulaCacheEdits.map((edit) => [edit.sheetId + '!' + edit.reference, edit]));
  const sourceFallbacks = new Map<string, CacheSource>();
  const calculation = calculateXlsxModel(ast.workbook, inputWorksheets, ast.sharedStrings, {
    ...options, ...selection, preserveUnavailable: true, numberFormatRanges: ast.numberFormatRanges,
    unavailableCache(key, cell, reason) {
      // A local cube and its dependents retain the last calculated value while the
      // source is unavailable. The original file may contain only a placeholder.
      if (ast.workbook.localCubes?.length && reason.name && localCubeFunctions.has(reason.name)) return;
      const item = pending.get(key);
      const saved = item?.sourceCache;
      if (!saved || saved.key!==key || saved.formula!==cell.formula || item.fieldError || cell.formulaMembership ||
          cell.metadata || cell.displayImage || cell.valueMetadataIndex!==undefined ||
          cell.content?.kind==='error' && cell.content.fallbackCode ||
          'cellMetadataIndex' in cell && cell.cellMetadataIndex!==undefined) return;
      sourceFallbacks.set(key, saved);
      return saved.content;
    },
    ...optionalField('bindingPlan', plan), captureBindings: (next) => { plan = next; },
    skipDataTables: (selection.automatic || selection.references !== undefined) && ast.workbook.calculation?.mode === 'autoNoTable',
  });
  if (plan) dependencyPlans.set(ast,plan);
  options.traceCalculation?.(calculation, selection);
  const metrics = calculation.metrics;
  const targets = new Set(calculation.targets);
  const targeted = metrics.reusedBindings ? Map.groupBy(calculation.targets,key => key.slice(0,key.lastIndexOf('!'))) : undefined;
  const unavailable = new Set(calculation.unavailable);
  const changes = new Map<string,Map<string,CachedResult>>();
  const worksheets = new Map(ast.worksheets);
  const arraysBySheet = Map.groupBy(calculation.arrayFollowers.values(), follower => follower.sheetId);
  let metadataCatalog=ast.metadataCatalog;
  const metadataEdits:GridEdit[]=[];
  const structuralChanges: StructuralChange[] = [];
  const changedParts: string[] = [];
  let omittedSpill = false;
  let dynamicMetadataPart: string | undefined;
  const application=ast.workbook.documentProperties?.extended?.Application;
  const missingDynamicSection = lostDynamicSection(metadataCatalog,typeof application==='string'?application:undefined);
  const dirty = markXlsxNodeEdited;
  for (const [sheetId, sheet] of worksheets) {
    if (selection.sheetId && selection.sheetId !== sheetId) continue;
    if(sheet.opaqueSource)continue;
    if(sheet.pages?.formulas===0 && !whatIfTables.has(sheetId) && !arraysBySheet.has(sheetId))continue;
    const cells = new Map<string,CachedResult>();
    const ranges = new Map<string,ReferenceRange>();
    const recovered = new Map<string,CacheSource>();
    const vacated = new Set<string>();
    let bindings: ReturnType<typeof createMetadataBindingPlanner<ToolCell>> | undefined;
    const whatIfEdits=whatIfTables.get(sheetId);
    const followerEdits = new Map<string,import('../spreadsheet/calculationTypes.js').FormulaValue>([...(whatIfEdits ?? []),...(arraysBySheet.get(sheetId) ?? []).map(entry => [entry.reference, entry.result] as const)]);
    const subset = targeted?.get(sheetId);
    if (targeted && !subset) continue;
    const batch = sheet.pages
      ? { paged:true as const, sheet, cells:sheet.cells.slice() }
      : { paged:false as const, sheet, cells:sheet.cells.slice() };
    const originals = batch.cells;
    const indices = subset?.map(key => cellOffset(originals,parseXlsxCellReference(key.slice(key.lastIndexOf('!')+1))));
    if (followerEdits.size) {
      const retained = new Set(originals.map((cell) => cell.reference));
      for (const reference of followerEdits.keys()) {
        if (retained.has(reference)) continue;
        const { row, column } = parseXlsxCellReference(reference);
        originals.push({ id: sheet.id + ':cell:' + reference, reference, row, column, phonetic: false });
      }
      if (originals.length !== sheet.cells.length) originals.sort((a, b) => a.row - b.row || a.column - b.column);
    }
    for (const cell of indices ? indices.map(index => originals[index]) : originals) {
      if (!cell) continue;
      const key = sheetId + '!' + cell.reference;
      const follower = followerEdits.has(cell.reference);
      const dynamicRange = calculation.dynamicRanges.get(key);
      if (!follower && !dynamicRange && !targets.has(key)) continue;
      const nodeId = `xlsx:cell:${sheetId}:${cell.reference}`;
      if (!follower && !dynamicRange && unavailable.has(key)) {
        const saved = sourceFallbacks.get(key);
        if (saved) {
          // Discard just this overlay. The compiler can keep the original
          // value, storage type and lexical form in the source part.
          pending.delete(key);
          recovered.set(cell.reference, saved);
          const result=calculation.results.get(key);
          if(result) cells.set(cell.reference,scalarResult(result,key));
          structuralChanges.push(Object.freeze({ kind: 'property', nodeId,
            property: 'formulaCache', ...optionalField('before', cell.content), ...optionalField('after', saved.content) }));
        }
        continue;
      }
      const result = scalarResult(follower ? followerEdits.get(cell.reference) : calculation.results.get(key), key);
      const content:{kind:string;value?:string|number|boolean;code?:string;preferredFormat?:string} =
        result.kind === 'text' ? { kind: 'formulaString', value: result.value } : result;
      const original = cell.formula && 'range' in cell.formula ? cell.formula.range : undefined;
      const oldRange = original?.reference;
      const range = dynamicRange && dynamicRange !== oldRange ? parseXlsxCellRangeReference(dynamicRange) : undefined;
      const changedRange = range && (!original || range.start.row !== original.start.row ||
        range.start.column !== original.start.column || range.end.row !== original.end.row || range.end.column !== original.end.column);
      const fieldError = result.code === '#FIELD!' && calculation.fieldError(key,result);
      const priorError = fieldError ? pending.get(key)?.fieldError : undefined;
      const errorContent = cell.content?.kind==='error' ? cell.content : undefined;
      const priorKey = priorError?.field ?? (fieldError && errorContent?.errorType===12
        ? cell.metadata?.richValue?.entries.find((entry)=>entry.key==='field')?.value : undefined);
      const fieldChanged = fieldError && priorKey !== undefined && (fieldError.field !== priorKey ||
        fieldError.propagated !== (priorError?.propagated ?? errorContent?.propagated));
      const sameCache = !fieldChanged && ((!cell.content && content.kind === 'blank')
        || cell.content?.kind === content.kind &&
          ('value' in cell.content ? cell.content.value : undefined) === content.value &&
          errorContent?.code === content.code &&
          ('preferredFormat' in cell.content ? cell.content.preferredFormat : undefined) === content.preferredFormat);
      const member=calculation.arrayFollowers.get(key);
      const changedMembership=!!member && (member.membership?.masterCell!==cell.formulaMembership?.masterCell ||
        member.membership?.range!==cell.formulaMembership?.range || member.membership?.kind!==cell.formulaMembership?.kind);
      // A propagated error alone does not establish a blocker at this
      // anchor. Neither do spelling changes such as E10:E10 -> E10.
      const restore = missingDynamicSection && dynamicRange && restoreDynamicBinding(cell,
        calculation.spillSources.get(key)?.blocked, Boolean(changedRange), result.kind);
      if (!restore && !changedRange && !changedMembership && sameCache) continue;
      const savedRange = dynamicRange ?? pending.get(key)?.dynamicRange;
      const metadata = cell.formula?.kind==='dynamicArray' ? cell.formula.dynamicMetadata : undefined;
      const normalize = metadata && needsXlsxDynamicUriEdit(metadata);
      if (normalize) dynamicMetadataPart = metadata.partPath;
      // For an imported t=array the evaluator only emits dynamicRange for
      // a spill-capable call with an explicit # / ANCHORARRAY consumer.
      const restoreDynamic = restore || pending.get(key)?.restoreDynamic;
      if (restore) structuralChanges.push(Object.freeze({kind:'property',nodeId,property:'formulaKind',
        before:'array',after:'dynamicArray'}));
      const metadataOnly = restore && !changedRange && sameCache && !pending.has(key);
      if (restoreDynamic) dynamicMetadataPart = metadataCatalog?.partPath;
      // Retire only bare followers. Formatting, bindings, explicit blank cells and
      // extensions remain independently owned after the dynamic result shrinks.
      const retire = member && !member.membership && result.kind==='blank'
        && cell.formulaMembership?.kind==='dynamicArray' && !cell.formula && cell.styleIndex===undefined
        && !cell.styleDiagnostic && !cell.phonetic && !cell.metadata && !cell.preserveOnSpillClear
        && cell.cellMetadataIndex===undefined && cell.valueMetadataIndex===undefined;
      if(retire)vacated.add(cell.reference);
      // A successful provider refresh supplies the new cache. Disconnection
      // must keep the captured values, including their resolved dependents.
      const saved = selection.providerRefresh ? undefined : sourceCache(key, cell, pending.get(key));
      pending.set(key, { sheetId, reference: cell.reference, result,
        ...(saved ? { sourceCache: saved } : {}),
        ...(fieldError && !sameCache ? {fieldError} : {}),
        ...(retire ? {retireFollower:true} : {}),
        ...(normalize ? {dynamicUriEdit:metadata} : {}), ...(restoreDynamic ? {restoreDynamic:true} : {}),
        ...(metadataOnly ? {metadataOnly:true} : {}), ...(follower ? { arrayFollower: true } : {}),
        ...(savedRange ? { dynamicRange: savedRange } : {}) });
      omittedSpill ||= !metadataOnly && requiresSpillRecalculation(result);
      cells.set(cell.reference, sameCache && errorContent?.fallbackCode ? errorContent : result);
      if (changedRange) {
        ranges.set(cell.reference, range);
        structuralChanges.push(Object.freeze({ kind: 'property', nodeId, property: 'spillRange', ...optionalField('before', oldRange), ...optionalField('after', dynamicRange) }));
      }
      // Replacing an extended error with a genuine #VALUE! must not
      // resurrect the previous rich error on reopen. Retain unrelated cm and vm records.
      // Direct references can inherit the source's vm via assign. Replace
      // only a resolved field error when recording its propagated value.
      const priorErrorValue = fieldError && fieldError.propagated && cell.metadata?.richValue
        ? resolveRichError({kind:'error',code:'#VALUE!'},cell.metadata) : undefined;
      const inherited=priorErrorValue && 'errorType' in priorErrorValue && priorErrorValue.errorType===12;
      if (!sameCache && (errorContent?.fallbackCode || inherited) && metadataCatalog) {
        bindings??=createMetadataBindingPlanner<ToolCell>(metadataCatalog);
        const records=bindings.filter(cell,()=>true);
        records.valueMetadata=records.valueMetadata.filter((r)=>r.type.name!==XLSX_RICH_VALUE_METADATA_NAME);
        bindings.update(cell.reference,cell,records);
      }
      if (!sameCache) structuralChanges.push(Object.freeze({ kind: 'property', nodeId, property: 'formulaCache', ...optionalField('before', cell.content), after: content }));
    }
    if (!cells.size) continue;
    const binding=bindings?.result();
    if(binding){
      metadataCatalog=binding.catalog;
      metadataEdits.push(Object.freeze({kind:'sheet.formulaCacheBindings',partPath:sheet.partPath,
        sheetId,metadataPlan:binding.write}));
    }
    changes.set(sheetId, cells);
    changedParts.push(sheet.partPath);
    const update = (index:number) => {
        const source = originals[index];
        if (!source) return;
        const value = cells.get(source.reference);
        if (!value) return;
        const content = value.kind === 'text' ? Object.freeze({ kind: 'formulaString', value: value.value })
          : value.kind === 'blank' ? undefined : value;
        const cell = binding?.cells.get(source.reference) ?? source;
        const saved = recovered.get(cell.reference);
        if (saved) {
          const { formulaResultSource, storageType: _storageType, content: _content, ...rest } = cell;
          originals[index] = Object.freeze({ ...rest, ...optionalField('content', saved.content), ...optionalField('storageType', saved.storageType) });
          return;
        }
        const range = ranges.get(cell.reference);
        const restore = pending.get(sheetId+'!'+cell.reference)?.restoreDynamic;
        let formula = cell.formula;
        if (formula && (formula.kind==='array' || formula.kind==='dynamicArray') && (restore || range)) {
          formula = Object.freeze({...formula, ...(restore ? {kind:'dynamicArray' as const} : {}), ...(range?{range}:{})});
        }
        const storageType = value.kind==='text' ? 'str' : value.kind==='error' ? 'e' : value.kind==='boolean' ? 'b' : undefined;
        const member=calculation.arrayFollowers.get(sheetId+'!'+cell.reference);
        const next:MutableCell={...cell,formulaResultSource:'calculated',...(formula?{formula}:{})};
        if (content === undefined) delete next.content; else next.content = content;
        if (storageType === undefined) delete next.storageType; else next.storageType = storageType;
        if (cell.formula && (!cell.displayImage || cell.displayImage.derived)) {
          const image = calculatedDisplayImage(ast.workbook.displayImages,value);
          if (image) next.displayImage = image;
          else if (cell.displayImage?.derived) delete next.displayImage;
        }
        if (member?.membership) {
          next.formulaMembership=member.membership;
          if (!cell.formulaMembership && cell.storageType!==undefined && !cell.content)
            next.preserveOnSpillClear=true;
        } else if (member) {
          delete next.formulaMembership;
          if (!content) delete next.formulaResultSource;
        }
        originals[index] = Object.freeze(next);
    };
    if (indices) {
      for (const index of indices) update(index);
    } else {
      for (let i=0; i<originals.length; i++) update(i);
    }
    let cellPresentations=sheet.cellPresentations;
    if(vacated.size && cellPresentations){
      const retained=new Map(cellPresentations);
      for(const ref of vacated)retained.delete(ref);
      cellPresentations=retained;
    }
    const finalCells = <C extends ToolCell>(items:C[]) => {
      const updated = Object.freeze(vacated.size ? items.filter(cell=>!vacated.has(cell.reference)) : items);
      inheritGroups(sheet.cells, updated);
      return updated;
    };
    const meta=dirty(sheet.meta);
    worksheets.set(sheetId,batch.paged
      ? Object.freeze({...batch.sheet, meta,cells:finalCells(batch.cells),cellPresentations})
      : Object.freeze({...batch.sheet, meta,cells:finalCells(batch.cells),cellPresentations}));
  }
  // The cache writer omits #SPILL! and requests recalculation in calcPr.
  // The workbook is part of this edit even for a standalone recalculate.
  if (omittedSpill) changedParts.push(ast.source.workbookPart);
  if (dynamicMetadataPart) changedParts.push(dynamicMetadataPart);
  for (const edit of pending.values()) {
    if (!edit.fieldError) continue;
    changedParts.push(...xlsxErrorCacheParts(ast));
    break;
  }
  const calculationFinished = unavailable.size === 0;
  const previous = selection.previousScalarAst;
  const mode = previous?.workbook.calculation;
  // Only replacements verified by the editor may inherit the original calcPr.
  // Never retire a pending load, chain rebuild, structural edit or failed pass.
  if (previous && mode?.mode === 'auto' && mode.calculationCompleted && !mode.fullCalculationOnLoad &&
      !mode.forceFullCalculation && !previous.workbook.calculationChain?.omissions &&
      !previous.parseDiagnostics.length &&
      !previous.metadataCatalog && previous.gridEdits.every(edit => 'scalarCacheCurrent' in edit && edit.scalarCacheCurrent) &&
      calculation.scalarCaches && !omittedSpill && !metadataEdits.length &&
      ast.gridEdits.every(edit => (edit.kind === 'sheet.setCell' || edit.kind === 'sheet.setTypedCell') &&
        !edit.formula && !edit.metadataPlan) &&
      !changedSparklineSource(ast, selection.references, changes)) {
    const gridEdits = Object.freeze(ast.gridEdits.map(edit => 'scalarCacheCurrent' in edit && edit.scalarCacheCurrent ? edit :
      Object.freeze({ ...edit, scalarCacheCurrent: true })));
    ast = Object.freeze({ ...ast, gridEdits });
    if (plan) dependencyPlans.set(ast, plan);
  }
  if (!changes.size) return { ast, changed: false, changedParts: [], calculationFinished, metrics };
  const dateSystem = xlsxCalendarSystem(ast.workbook);
  const projectCell = (cell: Omit<PreviewCell,'value'>, result: CachedResult, model: BoundWorksheet): PreviewCell => {
    let value = result.value ?? result.code ?? '';
    let rawValue = String(value);
    if (result.kind === 'boolean') {
      value = result.value ? 'TRUE' : 'FALSE';
      rawValue = result.value ? '1' : '0';
    }
    const next:PreviewCell = { ...cell, value, ...optionalField('rawValue', rawValue), occupied: result.kind !== 'blank', textKind: result.kind };
      if (rawValue === undefined) delete next.rawValue;
    if (calculation.arrayFollowers.has(model.id + '!' + cell.ref)) {
      next.formulaBarValue = String(value);
      delete next.richText;
      if (result.kind === 'blank') { delete next.hyperlink; delete next.cellImage; }
    }
    if (ast.workbook.displayImages && (cell.cellImage?.displayMode!==undefined || result.kind==='text')) {
      const slot=cellOffset(model.cells,parseXlsxCellReference(cell.ref));
      const binding=model.cells[slot]?.displayImage;
      if (binding?.picture) next.cellImage=displayImagePreview(binding);
      else if (cell.cellImage?.displayMode!==undefined) delete next.cellImage;
    }
    if (result.kind !== 'number' && result.kind !== 'text') return Object.freeze(next);
    const source = model.cellPresentations.get(cell.ref)?.resolvedStyle;
    const format = typeof cell.style?.numberFormat==='string' ? cell.style.numberFormat : 'General';
    const preferred = result.preferredFormat !== undefined && /^general$/iu.test(format);
    const display = applyXlsxNumberFormatToPreviewCell(next, result.value, preferred ? result.preferredFormat ?? format : format, dateSystem, source);
    // Preserve the underlying style so a changed preference can replace it.
    if (preferred) display.style.numberFormat = format;
    return Object.freeze(display);
  };
  const workbookPreview = ast.preview.workbook;
  const sheets = workbookPreview.sheets.map((sheet) => {
    const cells = changes.get(sheet.id);
    if (!cells) return sheet;
    const model = worksheets.get(sheet.id);
    if(!model) return sheet;
    if (!arraysBySheet.has(sheet.id) && !whatIfTables.has(sheet.id)) {
      const rows = sheet.rows.slice();
      const dirtyRows = new Set([...cells.keys()].map(ref => parseXlsxCellReference(ref).row));
      for (const index of dirtyRows) {
        const at = rowOffset(rows,index);
        const row = rows[at];
        if (row?.index !== index) continue;
        rows[at] = Object.freeze({ ...row, cells: Object.freeze(row.cells.map(cell => {
          const result=cells.get(cell.ref);
          return result ? projectCell(cell,result,model) : cell;
        })) });
      }
      return Object.freeze({ ...sheet, rows: Object.freeze(rows) });
    }
    const rows = new Map<number, PreviewRow>(sheet.rows.map((row) => [row.index, { ...row, cells: [...row.cells] }]));
    const existing = new Set<string>();
    for (const row of rows.values()) {
      (row).cells = (row).cells.filter((cell)=>!pending.get(sheet.id+'!'+cell.ref)?.retireFollower).map((cell) => {
        const result=cells.get(cell.ref);
        if (!result) return cell;
        existing.add(cell.ref);
        return projectCell(cell,result,model);
      });
    }
    for (const [ref, result] of cells) {
      if (existing.has(ref) || pending.get(sheet.id+'!'+ref)?.retireFollower) continue;
      const { row, column } = parseXlsxCellReference(ref);
      const current:PreviewRow = rows.get(row) ?? { index: row, cells: [] };
      current.cells.push(projectCell({ ref, row, column }, result, model));
      current.cells.sort((a, b) => a.column - b.column);
      rows.set(row, current);
    }
    return Object.freeze({ ...sheet, rows: Object.freeze([...rows.values()].sort((a, b) => a.index - b.index)
      .map((row) => Object.freeze({ ...row, cells: Object.freeze(row.cells) }))) });
  });
  const meta = dirty(ast.meta);
  const changedNodeIds = Object.freeze([...new Set(structuralChanges.map(change => change.nodeId))]);
  const next = Object.freeze({
      ...ast, meta, workbook: Object.freeze({ ...ast.workbook, meta }), worksheets,
      ...(metadataEdits.length?{metadataCatalog,gridEdits:Object.freeze([...ast.gridEdits,...metadataEdits])}:{}),
      formulaCacheEdits: Object.freeze([...pending.values()].map(edit=>Object.freeze(edit))),
      preview: Object.freeze({ ...ast.preview, workbook: Object.freeze({ ...workbookPreview, sheets: Object.freeze(sheets) }) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    });
  if (plan) dependencyPlans.set(next,plan);
  return Object.freeze({
    ast:next, changed: true, metrics,
    calculationFinished,
    changedParts: Object.freeze(changedParts),
    changedNodeIds,
    structuralChanges: Object.freeze(structuralChanges),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: 'workbook.recalculate' }),
  });
}
