import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxWorksheetEdit } from '../spreadsheet/spreadsheetTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { synchronizeGridBranch } from '../ast/worksheetBranches.js';
import { synchronizeSharedStringCounts } from '../spreadsheet/sharedStrings.js';
import { registerPassiveGridParts } from '../spreadsheet/gridSource.js';
import { writeXlsxCustomViewTargets } from '../spreadsheet/workbookEditor.js';
import { applyXlsxCommand } from '../spreadsheet/commandProtocol.js';
import { xlsxWorkbookPropertiesCommand } from '../ast/workbookProperties.js';
import { compactXlsxNativeRows } from '../spreadsheet/dataCompactionEditor.js';
import { appendXlsxNativeRecordGrid } from '../spreadsheet/recordFormEditor.js';
import { applyXlsxNativeReportCellWrites } from '../spreadsheet/analysisReportEditor.js';
import { applyXlsxPivotDefinition } from '../spreadsheet/pivotDefinitionEditor.js';
import { applyXlsxWorksheetEdit } from '../spreadsheet/editor.js';
import { applyXlsxWorksheetTypedCellEdit } from '../spreadsheet/worksheetGridEditor.js';
import { applyXlsxMergeCellsEdit, applyXlsxUnmergeCellsEdit } from '../spreadsheet/mergedCellEditor.js';
import { setXlsxMetadataIndexBaseHint } from '../spreadsheet/metadata.js';
import { preserveXlsxMetadataIndexDialect, writeXlsxCacheBindings } from '../spreadsheet/metadataEditor.js';
import { invalidateXlsxCalculationChain } from '../spreadsheet/calculationChain.js';
import { writeXlsxFormulaCaches } from '../spreadsheet/calculationEditor.js';
import { serializeXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { applyXlsxAutoFilterColumnEdits } from '../spreadsheet/filterEditor.js';
import { applyXlsxWorksheetRowPropertiesEdits } from '../spreadsheet/worksheetDimensionEditor.js';
import { writeXlsxRowVisibilitySource } from '../spreadsheet/rowVisibilitySource.js';
import { applyXlsxDefinedNameEdit } from '../spreadsheet/definedNameEditor.js';
import { appendXlsxConditionalStyle } from '../spreadsheet/styleEditor.js';
import { applyXlsxSetConditionalFormattingRuleEdit } from '../spreadsheet/conditionalFormattingEditor.js';
import { applyXlsxSetDataValidationEdit, applyXlsxDeleteDataValidationEdit } from '../spreadsheet/dataValidationEditor.js';

const NULLABLE_WORKSHEET_VIEW_FIELDS = new Set([
  'topLeftCell', 'colorId', 'zoomScale', 'zoomScaleNormal', 'zoomScaleSheetLayoutView',
  'zoomScalePageLayoutView', 'pane',
]);
const NULLABLE_WORKBOOK_VIEW_FIELDS = new Set([
  'x', 'y', 'width', 'height',
]);
const NULLABLE_CALCULATION_FIELDS = new Set([
  'calculationId', 'concurrentManualCount',
]);

import { readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from './partTrees.js';

// Resolve staged edits only for matching worksheet branches. The AST
// operation sees a detached draft, never an archive or a publication writer.
export function synchronizeGridBranches(parts: ReadonlyMap<string, import('../ast/xmlPart.js').XlsxXmlPart>, entries: Map<string, Uint8Array>, prior?: Map<string, any>) {
  for (const [path, original] of parts) {
    if (!entries.has(path)) continue;
    const staged = prior?.get(path);
    const before = staged && !(staged instanceof Uint8Array) ? staged : original;
    const updated = synchronizeGridBranch(before, () => readXlsxPartTree(entries, path));
    if (updated) writeXlsxPartTree(entries, path, updated);
  }
}

export function writeXlsxWorkbookChanges(entries: Map<string, Uint8Array>, ast: SpreadsheetSnapshot, options: Record<string, unknown> = {}, keepMetadataIndexBase = false) {
  if(ast.paged)registerPassiveGridParts(entries,ast.worksheets.values());
  return projectDomainEdits(entries, ast, options, keepMetadataIndexBase);
}

// Only a command which needs the same mutable source can consume pending
// domain patches. This target accepts XML trees and does not emit an archive.
export function bindXlsxDomainEdits(entries: Map<string, Uint8Array>, ast: SpreadsheetSnapshot, options: Record<string, unknown>) {
  if (!xlsxPartDrafts(entries)) throw new TypeError('Expected XLSX source node drafts');
  if(ast.paged)registerPassiveGridParts(entries,ast.worksheets.values());
  if (!ast.sheetOrderDirty && !Object.keys(ast).some(key =>
    (key.startsWith('dirty') || key.endsWith('Edits') || key === 'numberFormatRanges')
    && (Array.isArray(ast[key]) ? ast[key].length : Object.keys(ast[key] ?? {}).length))) return;
  projectDomainEdits(entries, ast, options, false);
}

function projectDomainEdits(entries: Map<string, Uint8Array>, ast: SpreadsheetSnapshot, options: Record<string, any>, keepMetadataIndexBase: boolean) {
  assertAst(ast);
  const metadataIndexBase = ast.metadataCatalog?.indexBase;
  setXlsxMetadataIndexBaseHint(entries, metadataIndexBase);
  // Each structural edit is an ordering barrier. Compile the intervening
  // scalar writes once per run without re-opening the sheet for every cell.
  for (let i = 0; i < ast.gridEdits.length;) {
    const first = ast.gridEdits[i];
    let end = i + 1;
    if (first.kind === 'sheet.setCell' && !first.metadataPlan) {
      while (end < ast.gridEdits.length) {
        const next = ast.gridEdits[end];
        if (next.kind !== first.kind || next.sheet !== first.sheet || next.metadataPlan) break;
        end++;
      }
    }
    if (end === i + 1) applyXlsxMaterializedGridEdit(entries, first, options);
    else {
      const changed = applyXlsxWorksheetEdit(entries, {
        kind:'scalarWrites', sheet:first.sheet, writes:ast.gridEdits.slice(i,end),
      }, undefined, true);
      if (changed.length && !ast.gridEdits.slice(i,end).every((edit: SpreadsheetEdit) => edit.scalarCacheCurrent))
        invalidateXlsxCalculationChain(entries, ast.gridEdits.slice(i,end).every((edit: SpreadsheetEdit)=>edit.preserveChain));
    }
    i = end;
  }
  if (ast.sharedStringCountsDirty) synchronizeSharedStringCounts(entries, ast.sharedStrings);
  for (const { index, style } of ast.differentialStyleEdits) appendXlsxConditionalStyle(entries,index,style);
  for (const { edit, uid } of ast.conditionalEdits) applyXlsxSetConditionalFormattingRuleEdit(entries, edit, undefined, uid);
  for (const { edit, uid } of ast.validationEdits) {
    if (edit.kind === 'sheet.setDataValidation') applyXlsxSetDataValidationEdit(entries, edit, uid);
    else applyXlsxDeleteDataValidationEdit(entries, edit);
  }
  for (const [sheetId, edits] of Map.groupBy(ast.filterEdits, (edit: import('../spreadsheet/filterEditor.js').FilterPlan & {sheetId:string}) => edit.sheetId)) {
    applyXlsxAutoFilterColumnEdits(entries, sheetId, edits);
    const database = (edits.findLast((edit: Record<string, any>) => edit.database) as Record<string, any>)?.database;
    if (database) applyXlsxDefinedNameEdit(entries, { kind: 'setDefinedName', scopeSheetId: sheetId, ...database });
  }
  for (const edits of Map.groupBy(ast.rowEdits, (edit: import('../spreadsheet/spreadsheetTypes.js').XlsxWorksheetRowPropertiesEdit) => edit.sheetId).values()) {
    applyXlsxWorksheetRowPropertiesEdits(entries, edits);
  }
  const visibilityEdits = new Set([
    ...[...ast.worksheets.values()].filter(sheet=>sheet.filterVisibilityDirty).map(sheet=>sheet.id),
    ...ast.filterEdits.map((edit: SpreadsheetEdit) => edit.sheetId),
    ...ast.rowEdits.filter((edit: SpreadsheetEdit) => 'hidden' in edit).map((edit: SpreadsheetEdit) => edit.sheetId),
  ]);
  for (const sheetId of visibilityEdits) {
    const worksheet = ast.worksheets.get(sheetId);
    if (worksheet?.filterVisibility) writeXlsxRowVisibilitySource(entries, worksheet);
  }
  materializeWorksheetProperties(entries, ast, options);
  materializeWorksheetViews(entries, ast, options);
  materializeWorksheetFormats(entries, ast, options);
  materializeSheetOrder(entries, ast, options);
  materializeColumns(entries, ast, options);
  for (const { sheetId, range, format } of ast.numberFormatRanges) {
    applyXlsxCommand(entries, {
      kind: 'sheet.setRangeStyle', sheetId, range: range.reference,
      style: { numberFormat: serializeXlsxNumberFormat(format) },
    }, options);
  }
  materializeWorkbookProperties(entries, ast, options);
  writeXlsxFormulaCaches(entries, ast.workbook as Parameters<typeof writeXlsxFormulaCaches>[1], ast.formulaCacheEdits);
  if (!keepMetadataIndexBase) {
    preserveXlsxMetadataIndexDialect(entries, metadataIndexBase);
    setXlsxMetadataIndexBaseHint(entries, undefined);
  }
  synchronizeGridBranches(ast.source.xmlParts,entries);
  return entries;
}

export function applyXlsxMaterializedGridEdit(entries: Map<string, Uint8Array>, edit: SpreadsheetEdit, options: Record<string, unknown>) {
  if (edit.kind === 'sheet.formulaCacheBindings') return writeXlsxCacheBindings(entries, edit);
  if (edit.kind === 'sheet.addPivotDefinition') return applyXlsxPivotDefinition(entries,edit);
  if (edit.kind === 'sheet.writeAnalysisCells') {
    applyXlsxNativeReportCellWrites(entries,edit);
    invalidateXlsxCalculationChain(entries);
    return;
  }
  if (edit.kind === 'sheet.appendRecordGrid') {
    appendXlsxNativeRecordGrid(entries,edit);
    invalidateXlsxCalculationChain(entries);
    return;
  }
  if (edit.kind === 'sheet.compactDataRows') {
    compactXlsxNativeRows(entries, edit);
    invalidateXlsxCalculationChain(entries);
    return;
  }
  if (edit.kind === 'sheet.setCell') {
    const changed = applyXlsxWorksheetEdit(entries, { ...edit, kind: 'setCell' } as XlsxWorksheetEdit, edit.metadataPlan, true);
    if (changed.length && !edit.scalarCacheCurrent) invalidateXlsxCalculationChain(entries,edit.preserveChain);
    return changed;
  }
  if (edit.kind === 'sheet.setTypedCell' && (edit.scalarCacheCurrent || edit.preserveChain)) {
    const changed = applyXlsxWorksheetTypedCellEdit(entries, edit as Parameters<typeof applyXlsxWorksheetTypedCellEdit>[1], edit.metadataPlan);
    if (changed.length && !edit.scalarCacheCurrent) invalidateXlsxCalculationChain(entries,true);
    return changed;
  }
  if (!edit.metadataPlan) return applyXlsxCommand(entries, edit, options);
  if (edit.kind === 'sheet.unmergeCells') return applyXlsxUnmergeCellsEdit(entries, edit as Parameters<typeof applyXlsxUnmergeCellsEdit>[1], edit.metadataPlan);
  let changed;
  if (edit.kind === 'sheet.mergeCells') changed = applyXlsxMergeCellsEdit(entries, edit as Parameters<typeof applyXlsxMergeCellsEdit>[1], edit.metadataPlan);
  else if (edit.kind === 'sheet.setTypedCell') changed = applyXlsxWorksheetTypedCellEdit(entries, edit as Parameters<typeof applyXlsxWorksheetTypedCellEdit>[1], edit.metadataPlan);
  else return applyXlsxCommand(entries, edit, options);
  if (changed.length) invalidateXlsxCalculationChain(entries);
  return changed;
}

function materializeWorksheetProperties(entries: OoxmlArchiveEntries, ast: SpreadsheetSnapshot, options: Record<string, any>) {
  for (const [sheetId, fields] of Object.entries(ast.dirtyWorksheetPropertyFields)) {
    const worksheet = ast.worksheets.get(sheetId);
    if (!worksheet) continue;
    applyXlsxCommand(entries, {
      kind: 'sheet.setProperties', sheetId,
      ...Object.fromEntries((fields as Record<string, any>).map((field: any) => [
        field, worksheet.properties[field] === undefined ? null : worksheet.properties[field],
      ])),
    }, options);
  }
}

function materializeWorksheetViews(entries: OoxmlArchiveEntries, ast: SpreadsheetSnapshot, options: Record<string, unknown>) {
  for (const descriptor of Object.values(ast.dirtyWorksheetViewFields)) {
    const worksheet = ast.worksheets.get((descriptor as Record<string, any>).sheetId);
    const view = worksheet?.views.find(({ workbookViewId }: Record<string, any>) => workbookViewId === (descriptor as Record<string, any>).workbookViewId);
    if (!view) continue;
    const command = {
      kind: 'sheet.setViewState' as const, sheetId: (descriptor as Record<string, any>).sheetId, workbookViewId: view.workbookViewId,
    };
    for (const field of (descriptor as Record<string, any>).fields) {
      command[field as keyof typeof command] = view[field] === undefined && NULLABLE_WORKSHEET_VIEW_FIELDS.has(field)
        ? null
        : structuredClone(view[field]);
    }
    applyXlsxCommand(entries, command, options);
  }
}

function materializeWorksheetFormats(entries: OoxmlArchiveEntries, ast: SpreadsheetSnapshot, options: Record<string, any>) {
  for (const [sheetId, fields] of Object.entries(ast.dirtyWorksheetFormatFields)) {
    const worksheet = ast.worksheets.get(sheetId);
    if (!worksheet?.format) continue;
    applyXlsxCommand(entries, {
      kind: 'sheet.setFormatProperties', sheetId,
      ...Object.fromEntries((fields as Record<string, any>).map((field: any) => [field, field === 'customHeight'
        ? worksheet.format.declaredCustomHeight ?? worksheet.format.customHeight : worksheet.format[field]])),
    }, options);
  }
}

function materializeSheetOrder(entries: Map<string, Uint8Array>, ast: SpreadsheetSnapshot, options: Record<string, unknown>) {
  if (ast.sheetOrderDirty) {
    for (const [position, sheet] of ast.workbook.sheets.entries()) {
      applyXlsxCommand(entries, { kind: 'workbook.moveSheet', sheetId: sheet.id, position }, options);
    }
  }
  if (ast.dirtySheetStateIds.length) {
    // Reveal all final visible sheets first so a valid sequence can never
    // hide the last visible sheet while coalescing repeated state edits.
    const dirty = new Set(ast.dirtySheetStateIds);
    const sheets = ast.workbook.sheets.filter(sheet => dirty.has(sheet.id));
    sheets.sort((a,b) => Number(b.state === 'visible') - Number(a.state === 'visible'));
    for (const sheet of sheets) applyXlsxCommand(entries, {
      kind: 'workbook.setSheetState', sheetId:sheet.id, state:sheet.state,
    }, options);
    if (ast.workbook.customWorkbookViews.length) writeXlsxCustomViewTargets(entries, ast.workbook as Parameters<typeof writeXlsxCustomViewTargets>[1]);
  }
}

function materializeColumns(entries: OoxmlArchiveEntries, ast: SpreadsheetSnapshot, options: Record<string, unknown>) {
  for (const span of ast.dirtyColumnSpans) {
    applyXlsxCommand(entries, {
      kind: 'sheet.setColumnProperties', sheetId: span.sheetId, min: span.min, max: span.max,
      width: null, styleIndex: null, hidden: null, bestFit: null, customWidth: null,
      phonetic: null, outlineLevel: null, collapsed: null,
    }, options);
    const worksheet = ast.worksheets.get(span.sheetId);
    for (const range of worksheet.columnRanges) {
      const min = Math.max(span.min, range.min);
      const max = Math.min(span.max, range.max);
      if (min <= max) applyXlsxCommand(entries, columnRangeCommand(span.sheetId, min, max, range), options);
    }
  }
}

function materializeWorkbookProperties(entries: OoxmlArchiveEntries, ast: SpreadsheetSnapshot, options: Record<string, any>) {
  const properties = xlsxWorkbookPropertiesCommand(ast);
  if (properties) applyXlsxCommand(entries, properties, options);
  for (const [viewId, fields] of Object.entries(ast.dirtyWorkbookViewFields)) {
    const view = ast.workbook.views.find(({ id }: { id: string }) => id === viewId);
    if (!view) continue;
    const command = { kind: 'workbook.setView' as const, viewId: view.id };
    for (const field of fields as string[]) {
      command[field as keyof typeof command] = NULLABLE_WORKBOOK_VIEW_FIELDS.has(field) && view[field] === undefined ? null : view[field];
    }
    applyXlsxCommand(entries, command, options);
  }
  if (ast.dirtyCalculationFields.length > 0) {
    applyXlsxCommand(entries, {
      kind: 'workbook.setCalculation',
      ...Object.fromEntries(ast.dirtyCalculationFields.map((field: any) => [
        field,
        ast.workbook.calculation[field] === undefined && NULLABLE_CALCULATION_FIELDS.has(field)
          ? null
          : ast.workbook.calculation[field],
      ])),
    }, options);
  }
}

function columnRangeCommand(sheetId: string, min: number, max: number, range: Record<string, any>) {
  const command: Record<string, any> = { kind: 'sheet.setColumnProperties' as const, sheetId, min, max };
  for (const field of ['width', 'styleIndex']) if (range[field] !== undefined) command[field] = range[field];
  for (const field of ['hidden', 'bestFit', 'customWidth', 'phonetic', 'collapsed']) {
    if (range[field]) command[field] = true;
  }
  if (range.outlineLevel > 0) command.outlineLevel = range.outlineLevel;
  return command;
}

function assertAst(ast: SpreadsheetSnapshot) {
  if (!ast || ast.kind !== 'xlsx.workbook-ast' || !ast.workbook || !(ast.worksheets instanceof Map)) {
    throw new TypeError('XLSX workbook AST is invalid');
  }
}
