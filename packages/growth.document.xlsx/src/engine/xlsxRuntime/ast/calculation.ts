import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import { lostDynamicSection, restoreDynamicBinding } from '../compatibility/source.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { calculatedDisplayImage, displayImagePreview } from '../compatibility/displayImages.js';
import { independentPages, recalculatePages } from './pagedWorkbook.js';
import { cellOffset, rowOffset, inheritGroups } from './gridIndex.js';
import { createMetadataBindingPlanner } from './metadataBindings.js';
import { xlsxErrorCacheParts } from '../spreadsheet/metadataPackage.js';
import { needsXlsxDynamicUriEdit } from '../spreadsheet/formulaMetadata.js';
import { resolveRichError, XLSX_RICH_VALUE_METADATA_NAME } from '../spreadsheet/metadata.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { calculateXlsxModel, requiresSpillRecalculation } from '../spreadsheet/formulaCalculation.js';
import { recalculateXlsxWhatIfTables } from './whatIfAnalysis.js';
import { applyXlsxNumberFormatToPreviewCell } from './numberFormatView.js';

/** Recover modern spill errors when SpreadsheetML omitted their legacy-incompatible caches. */
export function deriveUncachedXlsxSpillErrors(ast: SpreadsheetSnapshot) {
  if (independentPages(ast) || !ast.workbook.calculation?.forceFullCalculation) return ast;
  const references: [string,string][] = [];
  const uncached = new Map();
  for (const [sheetId, sheet] of ast.worksheets) {
    for (const cell of sheet.cells) {
      if (!cell.formula) continue;
      const missing = !cell.content || cell.content.kind === 'blank';
      if (missing) {
        const cells = uncached.get(sheetId) ?? new Set();
        cells.add(cell.reference);
        uncached.set(sheetId, cells);
      }
      // The target application may drop XLDAPR while retaining a t="array" anchor with
      // ANCHORARRAY dependents. The evaluator verifies both before spilling.
      if ((cell.formula.kind === 'dynamicArray' || cell.formula.kind === 'array')
          && (missing || cell.content.code === '#SPILL!')) {
        references.push([sheetId, cell.reference]);
      }
    }
  }
  if (!references.length || !uncached.size) return ast;
  const calculation = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, {
    references, preserveUnavailable: true, skipDataTables: true,
  });
  const spills = new Map();
  for (const [sheetId, cells] of uncached) {
    const errors = new Map();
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
    worksheets.set(sheetId, Object.freeze({ ...sheet, cells: Object.freeze(sheet.cells.map((cell: XlsxWorksheetCellModel) => errors.has(cell.reference)
      ? Object.freeze({ ...cell, content: errors.get(cell.reference), formulaResultSource: 'derived-on-open' }) : cell)) }));
  }
  const workbook = ast.preview.workbook;
  const sheets = workbook.sheets.map((sheet: Record<string, any>) => {
    const errors = spills.get(sheet.id);
    if (!errors) return sheet;
    const rows = sheet.rows.map((row: Record<string, any>) => !row.cells.some((cell: Record<string, any>) => errors.has(cell.ref)) ? row : Object.freeze({ ...row,
      cells: Object.freeze(row.cells.map((cell: Record<string, any>) => errors.has(cell.ref) ? Object.freeze({ ...cell, value: '#SPILL!',
        rawValue: '#SPILL!', occupied: true, textKind: 'error' }) : cell)),
    }));
    return Object.freeze({ ...sheet, rows: Object.freeze(rows) });
  });
  return Object.freeze({ ...ast, worksheets, preview: Object.freeze({ ...ast.preview,
    workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }),
  }) });
}

const dependencyPlans = new WeakMap();

// Only a pending calculation of the same scalar formula can fall back to
// the original part. Replacing the formula or moving it breaks that link.
function sourceCache(key: string, cell: XlsxWorksheetCellModel, edit: SpreadsheetEdit) {
  if (!cell.formula || cell.formula.kind !== 'normal' || cell.formulaMembership ||
      cell.metadata || cell.displayImage || cell.cellMetadataIndex !== undefined ||
      cell.valueMetadataIndex !== undefined || (cell.content as Record<string, any>)?.fallbackCode) return;
  if (edit) {
    const saved = edit.sourceCache;
    if (saved?.key === key && saved.formula === cell.formula && !edit.fieldError) return saved;
    return;
  }
  if ((cell as Record<string, any>).formulaResultSource || !['boolean', 'error', 'number', 'formulaString'].includes(cell.content?.kind!)) return;
  return Object.freeze({ key, formula: cell.formula, content: cell.content, storageType: cell.storageType });
}

export function recalculateXlsxAst(ast: SpreadsheetSnapshot, selection: Record<string, any>, options: Record<string, any>) {
  if(independentPages(ast)) return recalculatePages(ast,selection,options);
  let plan = selection.references && selection.previousScalarAst
    ? dependencyPlans.get(selection.previousScalarAst) : undefined;
  const whatIfTables = recalculateXlsxWhatIfTables(ast,selection,options);
  const inputWorksheets = new Map(ast.worksheets);
  for (const [id,outputs] of whatIfTables) {
    const sheet=ast.worksheets.get(id);
    inputWorksheets.set(id,{...sheet,cells:sheet.cells.map((cell: XlsxWorksheetCellModel)=>{
      const value=outputs.get(cell.reference);
      const content=value?.kind==='text' ? {kind:'formulaString',value:value.value} : value;
      return content ? {...cell,content} : cell;
    })});
  }
  const pending = new Map<string, SpreadsheetEdit>(ast.formulaCacheEdits.map((edit: SpreadsheetEdit) => [edit.sheetId + '!' + edit.reference, edit]));
  const originalCache = (key: string, cell: XlsxWorksheetCellModel) => {
    const edit = pending.get(key);
    return edit && sourceCache(key, cell, edit);
  };
  const calculation = calculateXlsxModel(ast.workbook, inputWorksheets, ast.sharedStrings, {
    ...options, ...selection, preserveUnavailable: true, numberFormatRanges: ast.numberFormatRanges,
    unavailableCache: (key: string, cell: Record<string, any>) => originalCache(key, cell as XlsxWorksheetCellModel)?.content,
    bindingPlan: plan, captureBindings: (next: unknown) => { plan = next; },
    skipDataTables: (selection.automatic || selection.references !== undefined) && ast.workbook.calculation?.mode === 'autoNoTable',
  });
  if (plan) dependencyPlans.set(ast,plan);
  options.traceCalculation?.(calculation, selection);
  const metrics = calculation.metrics;
  const targets = new Set(calculation.targets);
  const targeted = metrics.reusedBindings ? Map.groupBy(calculation.targets,key => key.slice(0,key.lastIndexOf('!'))) : undefined;
  const unavailable = new Set(calculation.unavailable);
  const changes = new Map();
  const worksheets = new Map(ast.worksheets);
  const arraysBySheet = Map.groupBy(calculation.arrayFollowers.values(), follower => follower.sheetId);
  let metadataCatalog=ast.metadataCatalog;
  const metadataEdits=[];
  const structuralChanges = [];
  const changedParts = [];
  let omittedSpill = false;
  let dynamicMetadataPart;
  const missingDynamicSection = lostDynamicSection(metadataCatalog, ast.workbook.documentProperties?.extended?.Application);
  const dirty = (meta: Record<string, unknown>) => meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
  for (const [sheetId, sheet] of worksheets) {
    if (selection.sheetId && selection.sheetId !== sheetId) continue;
    if(sheet.pages?.formulas===0 && !whatIfTables.has(sheetId) && !arraysBySheet.has(sheetId))continue;
    const cells = new Map();
    const ranges = new Map();
    const recovered = new Map();
    const vacated = new Set();
    let bindings;
    const whatIfEdits=whatIfTables.get(sheetId);
    const followerEdits = new Map<string,import('../spreadsheet/calculationTypes.js').FormulaValue>([...(whatIfEdits ?? []),...(arraysBySheet.get(sheetId) ?? []).map(entry => [entry.reference, entry.result] as const)]);
    const subset = targeted?.get(sheetId);
    if (targeted && !subset) continue;
    const originals = sheet.cells.slice();
    const indices = subset?.map(key => cellOffset(originals,parseXlsxCellReference(key.slice(key.lastIndexOf('!')+1))));
    if (followerEdits.size) {
      const retained = new Set(originals.map((cell: Record<string, unknown>) => cell.reference));
      for (const reference of followerEdits.keys()) {
        if (retained.has(reference)) continue;
        const { row, column } = parseXlsxCellReference(reference as string);
        originals.push({ id: sheet.id + ':cell:' + reference, reference, row, column, phonetic: false });
      }
      if (originals.length !== sheet.cells.length) originals.sort((a: Record<string, any>, b: Record<string, any>) => a.row - b.row || a.column - b.column);
    }
    for (const cell of indices ? indices.map(index => originals[index]) : originals) {
      const key = sheetId + '!' + cell.reference;
      const follower = followerEdits.has(cell.reference);
      const dynamicRange = calculation.dynamicRanges.get(key);
      if (!follower && !dynamicRange && !targets.has(key)) continue;
      const nodeId = `xlsx:cell:${sheetId}:${cell.reference}`;
      if (!follower && !dynamicRange && unavailable.has(key)) {
        const saved = originalCache(key, cell);
        if (saved) {
          // Discard just this overlay. The compiler can keep the original
          // value, storage type and lexical form in the source part.
          pending.delete(key);
          recovered.set(cell.reference, saved);
          cells.set(cell.reference, calculation.results.get(key));
          structuralChanges.push(Object.freeze({ kind: 'property', nodeId,
            property: 'formulaCache', before: cell.content, after: saved.content }));
        }
        continue;
      }
      const result = follower ? followerEdits.get(cell.reference)! : calculation.results.get(key)!;
      const content:{kind:string;value?:string|number|boolean;code?:string;preferredFormat?:string} =
        result.kind === 'text' ? { kind: 'formulaString', value: result.value } : result;
      const oldRange = cell.formula?.range?.reference;
      const range = dynamicRange && dynamicRange !== oldRange ? parseXlsxCellRangeReference(dynamicRange) : undefined;
      const original = cell.formula?.range;
      const changedRange = range && (!original || range.start.row !== original.start.row ||
        range.start.column !== original.start.column || range.end.row !== original.end.row || range.end.column !== original.end.column);
      const fieldError = result.code === '#FIELD!' && calculation.fieldError(key,result);
      const priorError = fieldError && (pending.get(key) as Record<string, any>)?.fieldError;
      const priorKey = priorError?.field ?? (fieldError && cell.content?.errorType===12
        ? cell.metadata?.richValue?.entries.find((entry: Record<string, unknown>)=>entry.key==='field')?.value : undefined);
      const fieldChanged = fieldError && priorKey !== undefined && (fieldError.field !== priorKey ||
        fieldError.propagated !== (priorError?.propagated ?? cell.content.propagated));
      const sameCache = !fieldChanged && ((!cell.content && content.kind === 'blank')
        || cell.content?.kind === content.kind && cell.content.value === content.value && cell.content.code === content.code
          && cell.content.preferredFormat === content.preferredFormat);
      const member=calculation.arrayFollowers.get(key);
      const changedMembership=!!member && (member.membership?.masterCell!==cell.formulaMembership?.masterCell ||
        member.membership?.range!==cell.formulaMembership?.range || member.membership?.kind!==cell.formulaMembership?.kind);
      // A propagated error alone does not establish a blocker at this
      // anchor. Neither do spelling changes such as E10:E10 -> E10.
      const restore = missingDynamicSection && dynamicRange && restoreDynamicBinding(cell,
        calculation.spillSources.get(key)?.blocked, changedRange!, result.kind);
      if (!restore && !changedRange && !changedMembership && sameCache) continue;
      const savedRange = dynamicRange ?? (pending.get(key) as Record<string, any>)?.dynamicRange;
      const metadata = cell.formula?.dynamicMetadata;
      const normalize = needsXlsxDynamicUriEdit(metadata);
      if (normalize) dynamicMetadataPart = metadata.partPath;
      // For an imported t=array the evaluator only emits dynamicRange for
      // a spill-capable call with an explicit # / ANCHORARRAY consumer.
      const restoreDynamic = restore || (pending.get(key) as Record<string, any>)?.restoreDynamic;
      if (restore) structuralChanges.push(Object.freeze({kind:'property',nodeId,property:'formulaKind',
        before:'array',after:'dynamicArray'}));
      const metadataOnly = restore && !changedRange && sameCache && !pending.has(key);
      if (restoreDynamic) dynamicMetadataPart = metadataCatalog.partPath;
      // Retire only bare followers. Formatting, bindings, explicit blank cells and
      // extensions remain independently owned after the dynamic result shrinks.
      const retire = member && !member.membership && result.kind==='blank'
        && cell.formulaMembership?.kind==='dynamicArray' && !cell.formula && cell.styleIndex===undefined
        && !cell.styleDiagnostic && !cell.phonetic && !cell.metadata && !cell.preserveOnSpillClear
        && cell.cellMetadataIndex===undefined && cell.valueMetadataIndex===undefined;
      if(retire)vacated.add(cell.reference);
      // A successful provider refresh supplies the new cache. Disconnection
      // must keep the captured values, including their resolved dependents.
      const saved = selection.providerRefresh ? undefined : sourceCache(key, cell, pending.get(key) as SpreadsheetEdit);
      pending.set(key, { sheetId, reference: cell.reference, result,
        ...(saved ? { sourceCache: saved } : {}),
        ...(fieldError && !sameCache ? {fieldError} : {}),
        ...(retire ? {retireFollower:true} : {}),
        ...(normalize ? {dynamicUriEdit:metadata} : {}), ...(restoreDynamic ? {restoreDynamic:true} : {}),
        ...(metadataOnly ? {metadataOnly:true} : {}), ...(follower ? { arrayFollower: true } : {}),
        ...(savedRange ? { dynamicRange: savedRange } : {}) });
      omittedSpill ||= !metadataOnly && requiresSpillRecalculation(result);
      cells.set(cell.reference, sameCache && cell.content?.fallbackCode ? cell.content : result);
      if (changedRange) {
        ranges.set(cell.reference, range);
        structuralChanges.push(Object.freeze({ kind: 'property', nodeId, property: 'spillRange', before: oldRange, after: dynamicRange }));
      }
      // Replacing an extended error with a genuine #VALUE! must not
      // resurrect the previous rich error on reopen. Retain unrelated cm and vm records.
      // Direct references can inherit the source's vm via assign. Replace
      // only a resolved field error when recording its propagated value.
      const priorErrorValue = fieldError && fieldError.propagated && cell.metadata?.richValue
        ? resolveRichError({kind:'error',code:'#VALUE!'},cell.metadata) : undefined;
      const inherited=priorErrorValue && 'errorType' in priorErrorValue && priorErrorValue.errorType===12;
      if (!sameCache && (cell.content?.fallbackCode || inherited) && metadataCatalog) {
        bindings??=createMetadataBindingPlanner(metadataCatalog);
        const records=bindings.filter(cell,()=>true);
        records.valueMetadata=records.valueMetadata.filter((r: Record<string, any>)=>r.type.name!==XLSX_RICH_VALUE_METADATA_NAME);
        bindings.update(cell.reference,cell,records);
      }
      if (!sameCache) structuralChanges.push(Object.freeze({ kind: 'property', nodeId, property: 'formulaCache', before: cell.content, after: content }));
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
    const update = (cell: XlsxWorksheetCellModel) => {
        const value = cells.get(cell.reference);
        if (!value) return cell;
        const content = value.kind === 'text' ? Object.freeze({ kind: 'formulaString', value: value.value })
          : value.kind === 'blank' ? undefined : value;
        cell=binding?.cells.get(cell.reference)??cell;
        const saved = recovered.get(cell.reference);
        if (saved) {
          const { formulaResultSource, ...rest } = cell as Record<string, any>;
          return Object.freeze({ ...rest, content: saved.content, storageType: saved.storageType });
        }
        const range = ranges.get(cell.reference);
        const restore = (pending.get(sheetId+'!'+cell.reference) as Record<string, any>)?.restoreDynamic;
        const formula = restore || range ? Object.freeze({ ...cell.formula,
          ...(restore ? { kind:'dynamicArray' } : {}), ...(range ? {range} : {}) }) : cell.formula;
        const storageType = ({ text: 'str', error: 'e', boolean: 'b' } as Record<string, string>)[value.kind];
        const member=calculation.arrayFollowers.get(sheetId+'!'+cell.reference);
        const next: Record<string, any>={...cell,content,storageType,formulaResultSource:'calculated',...(formula?{formula}:{})};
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
        return Object.freeze(next);
    };
    if (indices) {
      for (const index of indices) originals[index] = update(originals[index]);
    } else {
      for (let i=0; i<originals.length; i++) originals[i] = update(originals[i]);
    }
    const updated = Object.freeze(vacated.size ? originals.filter((cell: Record<string, unknown>)=>!vacated.has(cell.reference)) : originals);
    let cellPresentations=sheet.cellPresentations;
    if(vacated.size && cellPresentations){
      cellPresentations=new Map(cellPresentations);
      for(const ref of vacated)cellPresentations.delete(ref);
    }
    inheritGroups(sheet.cells, updated);
    worksheets.set(sheetId, Object.freeze({ ...sheet, meta:dirty(sheet.meta), cells:updated, cellPresentations }));
  }
  // The cache writer omits #SPILL! and requests recalculation in calcPr.
  // The workbook is part of this edit even for a standalone recalculate.
  if (omittedSpill) changedParts.push(ast.source.workbookPart);
  if (dynamicMetadataPart) changedParts.push(dynamicMetadataPart);
  if ((pending.values() as MapIterator<SpreadsheetEdit> & { some(predicate: (edit: SpreadsheetEdit) => boolean): boolean }).some((edit: SpreadsheetEdit) => edit.fieldError)) changedParts.push(...xlsxErrorCacheParts(ast));
  const calculationFinished = unavailable.size === 0;
  const previous = selection.previousScalarAst;
  const mode = previous?.workbook.calculation;
  // Only replacements verified by the editor may inherit the original calcPr.
  // Never retire a pending load, chain rebuild, structural edit or failed pass.
  if (mode?.mode === 'auto' && mode.calculationCompleted && !mode.fullCalculationOnLoad &&
      !mode.forceFullCalculation && !previous.workbook.calculationChain?.omissions &&
      !previous.parseDiagnostics.length &&
      !previous.metadataCatalog && previous.gridEdits.every((edit: SpreadsheetEdit) => edit.scalarCacheCurrent) &&
      calculation.scalarCaches && !omittedSpill && !metadataEdits.length &&
      ast.gridEdits.every((edit: SpreadsheetEdit) => (edit.kind === 'sheet.setCell' || edit.kind === 'sheet.setTypedCell') &&
        !edit.formula && !edit.metadataPlan)) {
    const gridEdits = Object.freeze(ast.gridEdits.map((edit: SpreadsheetEdit) => edit.scalarCacheCurrent ? edit :
      Object.freeze({ ...edit, scalarCacheCurrent: true })));
    ast = Object.freeze({ ...ast, gridEdits });
    if (plan) dependencyPlans.set(ast, plan);
  }
  if (!changes.size) return { ast, changed: false, changedParts: [], calculationFinished, metrics };
  const dateSystem = xlsxCalendarSystem(ast.workbook);
  const projectCell = (cell: Record<string, any>, result: Record<string, any>, model: Record<string, any>) => {
    let value = result.value ?? result.code ?? '';
    let rawValue = String(value);
    if (result.kind === 'boolean') {
      value = result.value ? 'TRUE' : 'FALSE';
      rawValue = result.value ? '1' : '0';
    }
    const next = { ...cell, value, rawValue, occupied: result.kind !== 'blank', textKind: result.kind,
      ...(calculation.arrayFollowers.has(model.id + '!' + cell.ref) ? { formulaBarValue: String(value), richText: undefined, ...(result.kind === 'blank' ? { hyperlink: undefined, cellImage: undefined } : {}) } : {}) };
    if (ast.workbook.displayImages && (cell.cellImage?.displayMode!==undefined || result.kind==='text')) {
      const slot=cellOffset(model.cells,parseXlsxCellReference(cell.ref));
      const binding=model.cells[slot]?.displayImage;
      if (binding?.picture) (next as Record<string, any>).cellImage=displayImagePreview(binding);
      else if (cell.cellImage?.displayMode!==undefined) delete next.cellImage;
    }
    if (result.kind !== 'number' && result.kind !== 'text') return Object.freeze(next);
    const source = model.cellPresentations.get(cell.ref)?.resolvedStyle;
    const format = cell.style?.numberFormat ?? 'General';
    const preferred = result.preferredFormat !== undefined && /^general$/iu.test(format);
    const display = applyXlsxNumberFormatToPreviewCell(next, value, preferred ? result.preferredFormat : format, dateSystem, source);
    // Preserve the underlying style so a changed preference can replace it.
    if (preferred) display.style.numberFormat = format;
    return Object.freeze(display);
  };
  const workbookPreview = ast.preview.workbook;
  const sheets = workbookPreview.sheets.map((sheet: Record<string, any>) => {
    const cells = changes.get(sheet.id);
    if (!cells) return sheet;
    const model = worksheets.get(sheet.id);
    if (!arraysBySheet.has(sheet.id) && !whatIfTables.has(sheet.id)) {
      const rows = sheet.rows.slice();
      const dirtyRows = new Set([...cells.keys()].map(ref => parseXlsxCellReference(ref).row));
      for (const index of dirtyRows) {
        const at = rowOffset(rows,index);
        const row = rows[at];
        if (row?.index !== index) continue;
        rows[at] = Object.freeze({ ...row, cells: Object.freeze(row.cells.map((cell: Record<string, unknown>) => cells.has(cell.ref)
          ? projectCell(cell, cells.get(cell.ref), model) : cell)) });
      }
      return Object.freeze({ ...sheet, rows: Object.freeze(rows) });
    }
    const rows = new Map<number, Record<string, any>>(sheet.rows.map((row: Record<string, any>) => [row.index, { ...row, cells: [...row.cells] }]));
    const existing = new Set();
    for (const row of rows.values()) {
      (row).cells = (row).cells.filter((cell: Record<string, unknown>)=>!(pending.get(sheet.id+'!'+cell.ref) as Record<string, any>)?.retireFollower).map((cell: Record<string, unknown>) => {
        if (!cells.has(cell.ref)) return cell;
        existing.add(cell.ref);
        return projectCell(cell, cells.get(cell.ref), model);
      });
    }
    for (const [ref, result] of cells) {
      if (existing.has(ref) || (pending.get(sheet.id+'!'+ref) as Record<string, any>)?.retireFollower) continue;
      const { row, column } = parseXlsxCellReference(ref);
      const current = (rows.get(row) ?? { index: row, cells: [] });
      current.cells.push(projectCell({ ref, row, column }, result, model));
      current.cells.sort((a: Record<string, any>, b: Record<string, any>) => a.column - b.column);
      rows.set(row, current);
    }
    return Object.freeze({ ...sheet, rows: Object.freeze([...rows.values()].sort((a: Record<string, any>, b: Record<string, any>) => a.index - b.index)
      .map((row: Record<string, unknown>) => Object.freeze({ ...row, cells: Object.freeze(row.cells) }))) });
  });
  const meta = dirty(ast.meta);
  const changedNodeIds = Object.freeze([...new Set(structuralChanges.map(change => change.nodeId))]);
  const next = Object.freeze({
      ...ast, meta, workbook: Object.freeze({ ...ast.workbook, meta }), worksheets,
      ...(metadataEdits.length?{metadataCatalog,gridEdits:Object.freeze([...ast.gridEdits,...metadataEdits])}:{}),
      formulaCacheEdits: Object.freeze([...pending.values()].map(Object.freeze)),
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
