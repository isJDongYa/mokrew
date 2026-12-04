// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/ast/workbookAst.mjs
import { planXlsxScalarMetadata } from './metadataBindings.js';
import { planAutoSum } from './autoSum.js';
import { deriveUncachedXlsxSpillErrors } from './calculation.js';
import { fallbackText, previewCellStyle, previewDataType, previewTextDetails, xlsxTextResources } from '../preview/spreadsheet.js';
import { parseXlsxMetadataModel } from '../spreadsheet/metadata.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { parseXlsxPreviewArchive } from '../preview/index.js';
import { parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { parseXlsxSharedStringTable } from '../spreadsheet/sharedStrings.js';
import { parseXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { parseXlsxWorkbookModel } from '../spreadsheet/workbookModel.js';
import { parseXlsxWorksheetModel } from '../spreadsheet/worksheetModel.js';
import {
  applyXlsxWorkbookPropertiesMutation,
} from './workbookProperties.js';
import { editXlsxAstMergedRanges, mergedRangeCoveringCell } from './mergedRanges.js';
import { inspectXlsxDataValidationInputs } from './validationView.js';
import { planXlsxConditionalFormattingEdit } from '../spreadsheet/conditionalFormattingEditor.js';
import { parseXlsxStylesModel, resolveXlsxDifferentialFormat } from '../spreadsheet/styles.js';
import { parseXlsxThemeModel } from '../spreadsheet/theme.js';
import { planTextToColumns } from './dataToolsView.js';
import { planCategorizedSubtotal, planMultiRangeConsolidation } from './analysisTools.js';
import { planNativeXlsxPivot, stageXlsxPivotDefinition } from './pivotTool.js';
import { deduplicateXlsxRows } from './deduplicateRows.js';
import { planXlsxRecordForm, prepareXlsxRecordAppend, xlsxRecordInputs } from './recordForm.js';
import { planXlsxDataValidationEdit } from '../spreadsheet/dataValidationEditor.js';
import { measureXlsxColumnDigitWidth, planXlsxAutoFit } from '../spreadsheet/layoutMetrics.js';
import { applyXlsxNumberFormatToPreviewCell, projectXlsxNumberFormatRows, xlsxNumberFormatSource } from './numberFormatView.js';
import {
  nextXlsxFilterVisibility, normalizeXlsxFilterColumn, updateXlsxFilterColumn, xlsxFilterRgb, xlsxFilterVisibility,
} from './worksheetFilters.js';

export const XLSX_WORKBOOK_AST_KIND = 'xlsx.workbook-ast';

export function parseXlsxWorkbookAst(entries, filePath, options = {}) {
  const workbookModel = parseXlsxWorkbookModel(entries);
  const parseDiagnostics = [];
  let metadataCatalog;
  try {
    metadataCatalog = parseXlsxMetadataModel(entries);
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'metadata', message: error.message }));
  }
  const worksheets = new Map(workbookModel.sheets
    .filter(({ kind }) => kind === 'worksheet')
    .map((sheet) => {
      let worksheet;
      try {
        worksheet = parseXlsxWorksheetModel(entries, sheet.id, metadataCatalog);
      } catch (error) {
        parseDiagnostics.push(Object.freeze({ partPath: sheet.partPath, message: error.message }));
        worksheet = Object.freeze({
          id: sheet.id,
          sheetId: sheet.sheetId,
          name: sheet.name,
          partPath: sheet.partPath,
          cells: Object.freeze([]),
          rows: Object.freeze([]),
          opaqueSource: true,
        });
      }
      return [sheet.id, Object.freeze({
        ...worksheet,
        meta: nodeMeta(`xlsx:worksheet:${sheet.id}`, sheet.partPath),
      })];
    }));
  const workbook = Object.freeze({
    ...workbookModel,
    meta: nodeMeta('xlsx:workbook', workbookModel.partPath),
  });
  let conditionalStyles = [];
  try {
    const styles = parseXlsxStylesModel(entries);
    if (styles?.differentialFormats.length) {
      const theme = parseXlsxThemeModel(entries);
      conditionalStyles = styles.differentialFormats.map((_, index) => resolveXlsxDifferentialFormat(styles, theme, index));
    }
  } catch { /* Unreadable worksheet styles are diagnosed by the worksheet parser. */ }
  let sharedStrings = [];
  try {
    sharedStrings = parseXlsxSharedStringTable(entries)?.items ?? [];
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'sharedStrings', message: error.message }));
  }
  let preview;
  let textResources;
  try {
    preview = freezePreview(parseXlsxPreviewArchive(filePath, entries, { resourceUrlBuilder: () => '' }));
    textResources = xlsxTextResources(entries);
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'preview', message: error.message }));
    preview = freezePreview(minimalPreview(filePath, workbookModel));
  }
  const ast = Object.freeze({
    kind: XLSX_WORKBOOK_AST_KIND,
    meta: workbook.meta,
    workbook,
    worksheets,
    metadataCatalog,
    columnDigitWidth: measureXlsxColumnDigitWidth(
      [...worksheets.values()].find(sheet => sheet.layout)?.layout.normalFont, options.layoutMetrics),
    sharedStrings: Object.freeze(sharedStrings),
    textResources,
    preview,
    resourcePaths: Object.freeze(Object.keys(preview.resources).sort()),
    dirtyNodeIds: Object.freeze([]),
    gridEdits: Object.freeze([]),
    formulaCacheEdits: Object.freeze([]),
    rowEdits: Object.freeze([]),
    filterEdits: Object.freeze([]),
    validationEdits: Object.freeze([]),
    conditionalStyles: Object.freeze(conditionalStyles),
    conditionalEdits: Object.freeze([]),
    differentialStyleEdits: Object.freeze([]),
    dirtyColumnSpans: Object.freeze([]),
    sheetOrderDirty: false,
    dirtySheetStateIds: Object.freeze([]),
    dirtyWorkbookPropertyFields: Object.freeze([]),
    dirtyWorkbookViewFields: Object.freeze({}),
    dirtyCalculationFields: Object.freeze([]),
    dirtyWorksheetPropertyFields: Object.freeze({}),
    dirtyWorksheetViewFields: Object.freeze({}),
    dirtyWorksheetFormatFields: Object.freeze({}),
    numberFormatRanges: Object.freeze([]),
    parseDiagnostics: Object.freeze(parseDiagnostics),
  });
  return deriveUncachedXlsxSpillErrors(ast);
}

export function applyXlsxWorkbookAstCommand(ast, command, options = {}) {
  assertXlsxWorkbookAst(ast);
  if (command.kind === 'workbook.moveSheet') return applySheetOrderMutation(ast, command);
  if (command.kind === 'workbook.setProperties') return applyXlsxWorkbookPropertiesMutation(ast, command);
  if (command.kind === 'workbook.setSheetState') return applySheetStateMutation(ast, command);
  if (command.kind === 'workbook.setView') return applyWorkbookViewMutation(ast, command);
  if (command.kind === 'workbook.setCalculation') return applyCalculationMutation(ast, command);
  if (command.kind === 'sheet.setProperties') return applyWorksheetPropertiesMutation(ast, command);
  if (command.kind === 'sheet.setViewState') return applyWorksheetViewMutation(ast, command);
  if (command.kind === 'sheet.setFormatProperties') return applyWorksheetFormatMutation(ast, command);
  if (command.kind === 'sheet.setRowProperties') return applyRowPropertiesMutation(ast, command);
  if (command.kind === 'sheet.removeDuplicates') return deduplicateXlsxRows(ast, command);
  if (command.kind === 'sheet.setConditionalFormattingRule' || command.kind === 'sheet.deleteConditionalFormattingRule') {
    return applyConditionalFormattingMutation(ast, command);
  }
  if (command.kind === 'sheet.setDataValidation' || command.kind === 'sheet.deleteDataValidation') {
    return applyDataValidationMutation(ast, command);
  }
  if (command.kind === 'sheet.setAutoFilterColumn') return applyFilterColumnMutation(ast, command);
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
      && Object.keys(command.style).length === 1) return applyNumberFormatMutation(ast, command);
  const mergedRanges = editXlsxAstMergedRanges(ast, command);
  if (mergedRanges) return mergedRanges;
  let mutations;
  let append;
  let report;
  if (command.kind === 'sheet.autoSumSelection') {
    const sheet = ast.worksheets.get(command.sheetId);
    if (!sheet || sheet.opaqueSource) throw new Error('找不到可编辑的工作表');
    mutations = planAutoSum(sheet,command.range).map(({cell,formula}) =>
      normalizeMutation(sheet.id,cell,{kind:'blank'},{kind:'normal',text:formula},'sheet.setTypedCell'));
  } else if (command.kind === 'sheet.appendRecord') {
    const form = planXlsxRecordForm(ast,command);
    if (form.blockers.length) throw new Error(form.blockers.join(' · '));
    if (command.destination !== form.destination) throw new Error('The record destination changed. Refresh the data form.');
    mutations = xlsxRecordInputs(form, command.values).map(field =>
      normalizeMutation(form.sheet.id,field.cell,field.content,field.formula,'sheet.setTypedCell'));
    append = prepareXlsxRecordAppend(ast,form);
  } else if (command.kind === 'sheet.createPivotTable') {
    report = planNativeXlsxPivot(ast,command);
    if (report.blockers.length) throw new Error(report.blockers.join(' · '));
    if (report.collisions.length) throw new Error('XLSX pivot destination is occupied: '+report.collisions.slice(0,20).join(', '));
    mutations = report.rows.flatMap(row=>row.fields.map(field=>
      normalizeMutation(report.sheet.id,field.cell,field.content,undefined,'sheet.setTypedCell')));
  } else if (command.kind === 'sheet.categorizedSubtotal' || command.kind === 'sheet.consolidateRanges') {
    const plan = report = command.kind === 'sheet.categorizedSubtotal' ? planCategorizedSubtotal(ast,command)
      : planMultiRangeConsolidation(ast,command);
    if (plan.blockers.length) throw new Error(plan.blockers.join(' · '));
    if (plan.collisions.length && command.allowOverwrite!==true) {
      throw new Error('XLSX report would overwrite '+plan.collisions.slice(0,20).join(', '));
    }
    mutations = plan.rows.flatMap(row=>row.fields.map(field=>
      normalizeMutation(plan.sheet.id,field.cell,field.content,field.formula,'sheet.setTypedCell')));
  } else if (command.kind === 'sheet.textToColumns') {
    const plan = planTextToColumns(ast, command);
    if (plan.collisions.length && command.allowOverwrite !== true) {
      throw new Error('XLSX split would overwrite ' + plan.collisions.join(', '));
    }
    mutations = plan.rows.flatMap(row => row.fields.map(field =>
      normalizeMutation(plan.sheet.id, field.cell, field.content, undefined, 'sheet.setTypedCell')));
  } else mutations = cellMutations(command);
  if (!mutations) return undefined;
  // Formula group creation and destruction can allocate their own metadata types and records.
  if (ast.metadataCatalog && mutations.some(mutation => {
    const sheet = ast.workbook.sheets.find(({ id, name }) => id === mutation.sheet || name === mutation.sheet);
    const previous = ast.worksheets.get(sheet?.id)?.cells.find(cell => cell.reference === mutation.cell);
    return !!previous?.formulaMembership || [previous?.formula, mutation.formula].some(formula => formula && formula.kind !== 'normal');
  })) return undefined;
  let next = append?.ast ?? ast;
  const results = [];
  for (const mutation of mutations) {
    const result = applyCellMutation(next, mutation);
    next = result.ast;
    if (result.changed) results.push(result);
  }
  if (results.length === 0) return noChange(ast);
  if (report && !next.metadataCatalog) {
    const edits = next.gridEdits.slice(-results.length);
    const write = Object.freeze({kind:'sheet.writeAnalysisCells',sheetId:report.sheet.id,writes:Object.freeze(edits)});
    next = Object.freeze({...next,gridEdits:Object.freeze([...next.gridEdits.slice(0,-results.length),write])});
  }
  const pivot = report?.definition ? stageXlsxPivotDefinition(next,report) : undefined;
  if (pivot) next=pivot.ast;
  const issues = inspectXlsxDataValidationInputs(next, mutations, options);
  const blocking = issues.find(issue => issue.severity === 'stop');
  const confirmation = blocking ?? (options.validationAccepted === true ? undefined : issues[0]);
  if (confirmation && options.collectValidation !== true) {
    const defaults = { stop: 'XLSX data validation rejected the input', warning: 'XLSX data validation warning', information: 'XLSX data validation information' };
    throw new Error([confirmation.title || defaults[confirmation.severity], confirmation.message, confirmation.cell].filter(Boolean).join(' · '));
  }
  return Object.freeze({
    ast: next,
    changed: true,
    ...(issues.length ? { validationIssues: issues } : {}),
    validateMaterialization: true,
    changedNodeIds: Object.freeze([...new Set([...(append?.changedNodeIds ?? []), ...(pivot ? [pivot.table.id] : []), ...results.flatMap(({ changedNodeIds }) => changedNodeIds)])]),
    structuralChanges: Object.freeze([...(append?.changes ?? []), ...(pivot ? [{kind:'insert',nodeId:pivot.table.id,after:pivot.table}] : []), ...results.flatMap(({ structuralChanges }) => structuralChanges)]),
    inverse: Object.freeze(append || pivot ? {kind:'xlsx.internal.restore',commandKind:command.kind} : {
      kind: 'document.batch',
      commands: Object.freeze(results.map(({ inverse }) => inverse).reverse()),
    }),
  });
}

function applyConditionalFormattingMutation(ast, command) {
  const sheet = ast.worksheets.get(command.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${command.sheetId}`);
  const { format, ...raw } = command;
  const patch = conditionalStyle(format);
  const sourceId = sheet.conditionalFormattingRules.find(rule => rule.id === raw.ruleId)?.dxfId;
  const previous = sourceId === undefined ? undefined : ast.conditionalStyles[sourceId];
  const style = patch && deepFreeze({ ...previous, ...patch,
    ...(patch.font ? { font: { ...previous?.font, ...patch.font } } : {}),
  });
  const styles = style ? Object.freeze([...ast.conditionalStyles, style]) : ast.conditionalStyles;
  const edit = deepFreeze(structuredClone(style ? { ...raw, dxfId: styles.length - 1 } : raw));
  const { rules, formattings } = planXlsxConditionalFormattingEdit(sheet, edit);
  const conditionalFormattingRules = rules.map(rule => {
    if (rule.dxfId === undefined) return rule;
    const differentialStyle = styles[rule.dxfId];
    if (!differentialStyle) throw new RangeError('XLSX conditional formatting style index is invalid');
    return Object.freeze({ ...rule, differentialStyle });
  });
  if (!style && JSON.stringify(conditionalFormattingRules) === JSON.stringify(sheet.conditionalFormattingRules)) {
    return Object.freeze({ ...noChange(ast), validateMaterialization: true });
  }
  const meta = dirtyMeta(ast.meta);
  const worksheets = new Map(ast.worksheets);
  const nodeId = `xlsx:conditional-formats:${sheet.id}`;
  worksheets.set(sheet.id, Object.freeze({ ...sheet, meta: dirtyMeta(sheet.meta), conditionalFormattings: formattings,
    conditionalFormattingRules: Object.freeze(conditionalFormattingRules) }));
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta, workbook: Object.freeze({ ...ast.workbook, meta }), worksheets,
      conditionalStyles: styles, conditionalEdits: Object.freeze([...ast.conditionalEdits, Object.freeze({ edit })]),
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

function conditionalStyle(input) {
  if (input === undefined) return undefined;
  const fontToggles = ['bold', 'italic', 'strike'];
  if (!input || typeof input !== 'object' || Array.isArray(input)
      || fontToggles.some(key => input[key] !== undefined && typeof input[key] !== 'boolean')) {
    throw new TypeError('XLSX conditional formatting style is invalid');
  }
  function color(value) {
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
  return deepFreeze({
    ...(fill ? { fill: { kind: 'pattern', pattern: 'solid', background: fill } } : {}),
    ...(Object.keys(font).length ? { font } : {}),
  });
}

function applyDataValidationMutation(ast, command) {
  const sheet = ast.worksheets.get(command.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${command.sheetId}`);
  const { validations, collections, existing, rule, uid } = planXlsxDataValidationEdit(sheet, command);
  if (JSON.stringify(validations) === JSON.stringify(sheet.dataValidations)
      && JSON.stringify(collections) === JSON.stringify(sheet.dataValidationCollections)) {
    return Object.freeze({ ...noChange(ast), validateMaterialization: true });
  }
  const nodeId = `xlsx:validation:${rule?.id ?? existing.id}`;
  const meta = dirtyMeta(ast.meta);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(sheet.id, Object.freeze({ ...sheet, meta: dirtyMeta(sheet.meta),
    dataValidations: validations, dataValidationCollections: collections }));
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta, workbook: Object.freeze({ ...ast.workbook, meta }), worksheets,
      validationEdits: Object.freeze([...ast.validationEdits, Object.freeze({ edit: deepFreeze(structuredClone(command)), uid })]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true, validateMaterialization: true, changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: rule ? existing ? 'replace' : 'insert' : 'delete', nodeId, before: existing, after: rule,
    })]),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
}

function applyGeometryFit(ast, command, options) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet || worksheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${command.sheetId}`);
  const source = ast.preview.workbook.sheets.find(({ id }) => id === command.sheetId);
  const rows = projectXlsxNumberFormatRows(ast, worksheet, source?.rows ?? []);
  const column = command.kind === 'sheet.autoFitColumns';
  const plan = planXlsxAutoFit(worksheet, rows, command, column ? 'column' : 'row', ast.columnDigitWidth, options);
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
    structuralChanges: Object.freeze(results.flatMap(result => result.structuralChanges)),
    inverse: Object.freeze({ kind: 'document.batch', commands: Object.freeze(results.map(result => result.inverse).reverse()) }),
  });
}

function applyNumberFormatMutation(ast, command) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet || worksheet.opaqueSource) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  const range = parseXlsxCellRangeReference(command.range);
  if (typeof command.style.numberFormat !== 'string' || !command.style.numberFormat.trim()) {
    throw new TypeError('XLSX number format is empty');
  }
  const format = parseXlsxNumberFormat(command.style.numberFormat);
  const latest = ast.numberFormatRanges.at(-1);
  if (latest?.sheetId === worksheet.id && latest.range.reference === range.reference &&
      latest.format.source === format.source) return noChange(ast);
  const meta = dirtyMeta(ast.meta);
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
  'published', 'codeName', 'filterMode', 'enableFormatConditionsCalculation', 'fitToPage',
]);

function applyWorksheetPropertiesMutation(ast, command) {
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
    properties: deepFreeze(properties),
    meta: dirtyMeta(worksheet.meta),
  }));
  const rootMeta = dirtyMeta(ast.meta);
  const nodeId = `xlsx:worksheet:${command.sheetId}`;
  const inverse = { kind: 'sheet.setProperties', sheetId: command.sheetId };
  for (const field of changedFields) inverse[field] = worksheet.properties?.[field] ?? null;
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

function validateWorksheetPropertiesMutation(command) {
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

function applyWorksheetViewMutation(ast, command) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  if (!Number.isSafeInteger(command.workbookViewId) || command.workbookViewId < 0
    || command.workbookViewId >= Math.max(1, ast.workbook.views.length)) {
    throw new TypeError(`XLSX workbookViewId is invalid: ${command.workbookViewId}`);
  }
  const viewIndex = worksheet.views.findIndex(({ workbookViewId }) => workbookViewId === command.workbookViewId);
  if (viewIndex < 0) return undefined;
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
  views[viewIndex] = deepFreeze(nextView);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(command.sheetId, Object.freeze({
    ...worksheet, views: Object.freeze(views), meta: dirtyMeta(worksheet.meta),
  }));
  const key = `${command.sheetId}\0${command.workbookViewId}`;
  const previousDirty = ast.dirtyWorksheetViewFields[key];
  const rootMeta = dirtyMeta(ast.meta);
  const nodeId = `xlsx:worksheet-view:${command.sheetId}:${command.workbookViewId}`;
  const inverse = { kind: 'sheet.setViewState', sheetId: command.sheetId, workbookViewId: command.workbookViewId };
  for (const field of changedFields) {
    inverse[field] = previous[field] === undefined && NULLABLE_WORKSHEET_VIEW_FIELDS.has(field)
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

function normalizeWorksheetViewValue(field, value, previous) {
  if (value === null) return undefined;
  if (field === 'topLeftCell') return formatCellReference(value);
  if (field === 'pane') {
    const pane = { ...(previous ?? {}), ...structuredClone(value) };
    if (pane.topLeftCell !== undefined) pane.topLeftCell = formatCellReference(pane.topLeftCell);
    pane.activePane ??= 'topLeft';
    pane.state ??= 'split';
    return deepFreeze(pane);
  }
  if (field === 'selections') return Object.freeze(value.map((selection) => deepFreeze({
    pane: selection.pane ?? 'topLeft',
    activeCell: formatCellReference(selection.activeCell ?? 'A1'),
    activeCellId: selection.activeCellId ?? 0,
    ranges: Object.freeze((selection.ranges ?? ['A1']).map((range) => parseXlsxCellRangeReference(range).reference)),
  })));
  return structuredClone(value);
}

function formatCellReference(value) {
  const reference = parseXlsxCellReference(value);
  return cellReference(reference.row, reference.column);
}

const WORKSHEET_FORMAT_FIELDS = Object.freeze([
  'baseColumnWidth', 'defaultColumnWidth', 'defaultRowHeight', 'customHeight', 'zeroHeight',
  'thickTop', 'thickBottom', 'dyDescent',
]);

function applyWorksheetFormatMutation(ast, command) {
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  const touched = WORKSHEET_FORMAT_FIELDS.filter((field) => command[field] !== undefined);
  if (touched.length === 0) return noChange(ast);
  if (touched.some((field) => command[field] === null)) return undefined;
  const previous = worksheet.format ?? worksheetFormatWithOutlineCaches(worksheet, worksheet.rows, worksheet.columnRanges);
  const format = { ...previous };
  for (const field of touched) format[field] = command[field];
  if (JSON.stringify(previous) === JSON.stringify(format)) return noChange(ast);
  const worksheets = new Map(ast.worksheets);
  worksheets.set(command.sheetId, Object.freeze({
    ...worksheet, format: deepFreeze(format), meta: dirtyMeta(worksheet.meta),
  }));
  const rootMeta = dirtyMeta(ast.meta);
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
      ...Object.fromEntries(touched.map((field) => [field, previous[field]])),
    }),
  });
}

function applySheetOrderMutation(ast, command) {
  const previousPosition = ast.workbook.sheets.findIndex(({ id }) => id === command.sheetId);
  if (previousPosition < 0) throw new Error(`XLSX sheet was not found: ${command.sheetId}`);
  if (!Number.isSafeInteger(command.position) || command.position < 0
    || command.position >= ast.workbook.sheets.length) {
    throw new TypeError(`XLSX sheet position must be between 0 and ${ast.workbook.sheets.length - 1}: ${command.position}`);
  }
  if (previousPosition === command.position) return noChange(ast);
  const sheets = [...ast.workbook.sheets];
  const [moved] = sheets.splice(previousPosition, 1);
  sheets.splice(command.position, 0, moved);
  const positionedSheets = Object.freeze(sheets.map((sheet, position) => Object.freeze({ ...sheet, position })));
  const views = Object.freeze(ast.workbook.views.map((view) => Object.freeze({
    ...view,
    firstSheet: movedSheetIndex(view.firstSheet, previousPosition, command.position),
    activeSheet: movedSheetIndex(view.activeSheet, previousPosition, command.position),
  })));
  const rootMeta = dirtyMeta(ast.meta);
  const nodeId = 'xlsx:workbook:sheets';
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({
        ...ast.workbook, sheets: positionedSheets, views, meta: rootMeta,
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

function movedSheetIndex(value, from, to) {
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

function applyCalculationMutation(ast, command) {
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
  const rootMeta = dirtyMeta(ast.meta);
  const nodeId = 'xlsx:workbook:calculation';
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, calculation: deepFreeze(calculation), meta: rootMeta }),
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

function applySheetStateMutation(ast, command) {
  const sheetIndex = ast.workbook.sheets.findIndex(({ id }) => id === command.sheetId);
  if (sheetIndex < 0) throw new Error(`XLSX sheet was not found: ${command.sheetId}`);
  if (!['visible', 'hidden', 'veryHidden'].includes(command.state)) {
    throw new TypeError(`XLSX sheet state is invalid: ${command.state}`);
  }
  const previous = ast.workbook.sheets[sheetIndex];
  if (previous.state === command.state) return noChange(ast);
  const replacement = ast.workbook.sheets.find(({ id, state }) => id !== previous.id && state === 'visible');
  if (command.state !== 'visible' && !replacement) {
    throw new Error('XLSX workbook must retain at least one visible sheet');
  }
  const sheets = [...ast.workbook.sheets];
  sheets[sheetIndex] = Object.freeze({ ...previous, state: command.state });
  const changedViews = [];
  const views = ast.workbook.views.map((view) => {
    if (command.state === 'visible' || !replacement
      || (view.activeSheet !== previous.position && view.firstSheet !== previous.position)) return view;
    changedViews.push(view.id);
    return Object.freeze({
      ...view,
      activeSheet: view.activeSheet === previous.position ? replacement.position : view.activeSheet,
      firstSheet: view.firstSheet === previous.position ? replacement.position : view.firstSheet,
    });
  });
  const rootMeta = dirtyMeta(ast.meta);
  const workbook = Object.freeze({
    ...ast.workbook,
    meta: rootMeta,
    sheets: Object.freeze(sheets),
    views: Object.freeze(views),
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

function applyWorkbookViewMutation(ast, command) {
  if (typeof command.viewId !== 'string' || !/^workbook:view:(0|[1-9]\d*)$/u.test(command.viewId)) {
    throw new TypeError(`Invalid XLSX workbook view id: ${command.viewId}`);
  }
  const viewIndex = ast.workbook.views.findIndex(({ id }) => id === command.viewId);
  if (viewIndex < 0) return undefined;
  validateWorkbookViewMutation(command);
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
  const rootMeta = dirtyMeta(ast.meta);
  const nodeId = `xlsx:${previous.id}`;
  const inverse = { kind: 'workbook.setView', viewId: previous.id };
  for (const field of changedFields) {
    inverse[field] = NULLABLE_WORKBOOK_VIEW_FIELDS.has(field) && previous[field] === undefined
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

function validateWorkbookViewMutation(command) {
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

function validateViewInteger(value, field, minimum, maximum, nullable) {
  if (value === undefined || (nullable && value === null)) return;
  if (!Number.isSafeInteger(value) || value < minimum || value > maximum) {
    throw new TypeError(`XLSX workbook view ${field} is invalid: ${value}`);
  }
}

function addDirtyWorkbookViewFields(current, additions) {
  const next = Object.fromEntries(Object.entries(current).map(([viewId, fields]) => [viewId, [...fields]]));
  for (const [viewId, fields] of additions) next[viewId] = [...new Set([...(next[viewId] ?? []), ...fields])];
  return Object.freeze(Object.fromEntries(Object.entries(next).map(([viewId, fields]) => [
    viewId, Object.freeze(fields),
  ])));
}

function updatePreviewSheetState(preview, sheetId, state) {
  return Object.freeze({
    ...preview,
    workbook: Object.freeze({
      ...preview.workbook,
      sheets: Object.freeze(preview.workbook.sheets.map((sheet) => (
        sheet.id === sheetId ? Object.freeze({ ...sheet, state }) : sheet
      ))),
    }),
  });
}

function applyColumnPropertiesMutation(ast, command) {
  if (!Number.isSafeInteger(command.min) || !Number.isSafeInteger(command.max)
    || command.min < 1 || command.max > 16_384 || command.min > command.max) {
    throw new TypeError(`XLSX column range is invalid: ${command.min}:${command.max}`);
  }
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
    meta: dirtyMeta(worksheet.meta),
  }));
  const nodeId = `xlsx:columns:${sheet.id}:${command.min}:${command.max}`;
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  dirtyNodeIds.add(nodeId);
  const rootMeta = dirtyMeta(ast.meta);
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

function normalizeColumnRanges(effective) {
  const ranges = [];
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

function columnRangeProperties(range) {
  const properties = {};
  for (const field of ['width', 'styleIndex', 'hidden', 'bestFit', 'customWidth', 'phonetic', 'outlineLevel', 'collapsed']) {
    if (range[field] !== undefined) properties[field] = range[field];
  }
  return properties;
}

function columnRangeHasProperties(range) {
  return range.width !== undefined || range.styleIndex !== undefined || range.hidden || range.bestFit
    || range.customWidth || range.phonetic || range.outlineLevel > 0 || range.collapsed;
}

function mergeColumnSpans(current, next) {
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

function columnRangeCommand(sheetId, min, max, range) {
  const command = { kind: 'sheet.setColumnProperties', sheetId, min, max };
  for (const field of ['width', 'styleIndex']) if (range[field] !== undefined) command[field] = range[field];
  for (const field of ['hidden', 'bestFit', 'customWidth', 'phonetic', 'collapsed']) if (range[field]) command[field] = true;
  if (range.outlineLevel > 0) command.outlineLevel = range.outlineLevel;
  return command;
}

function columnRangeInverse(sheetId, min, max, ranges) {
  const reset = Object.freeze({
    kind: 'sheet.setColumnProperties', sheetId, min, max,
    width: null, styleIndex: null, hidden: null, bestFit: null, customWidth: null,
    phonetic: null, outlineLevel: null, collapsed: null,
  });
  const commands = [reset];
  for (const range of ranges) {
    const overlapMin = Math.max(min, range.min);
    const overlapMax = Math.min(max, range.max);
    if (overlapMin <= overlapMax) commands.push(Object.freeze(columnRangeCommand(
      sheetId, overlapMin, overlapMax, range,
    )));
  }
  return Object.freeze({ kind: 'document.batch', commands: Object.freeze(commands) });
}

function applyRowPropertiesMutation(ast, command) {
  const sheet = ast.workbook.sheets.find(({ id }) => id === command.sheetId);
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!sheet || !worksheet) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  const previous = worksheet.rows.find(({ index }) => index === command.row);
  const base = previous ?? defaultWorksheetRow(sheet.id, command.row);
  const visibility = command.hidden !== undefined && (worksheet.autoFilter || worksheet.filterVisibility)
    ? xlsxFilterVisibility(worksheet, ast.sharedStrings, ast.conditionalStyles) : undefined;
  const nextRow = { ...base };
  for (const field of ['styleIndex', 'height', 'dyDescent']) {
    if (command[field] === null) delete nextRow[field];
    else if (command[field] !== undefined) nextRow[field] = command[field];
  }
  for (const field of ['customFormat', 'hidden', 'customHeight', 'collapsed', 'thickTop', 'thickBottom', 'phonetic']) {
    if (command[field] === null) nextRow[field] = false;
    else if (command[field] !== undefined) nextRow[field] = command[field];
  }
  if (command.outlineLevel === null) nextRow.outlineLevel = 0;
  else if (command.outlineLevel !== undefined) nextRow.outlineLevel = command.outlineLevel;
  if (command.styleIndex !== undefined && command.customFormat === undefined) nextRow.customFormat = command.styleIndex !== null;
  if (command.height !== undefined && command.customHeight === undefined) nextRow.customHeight = command.height !== null;
  let filterVisibility = worksheet.filterVisibility;
  let manualChanged = false;
  if (visibility) {
    const manual = new Set(visibility.manual);
    const hiding = command.hidden === true;
    manualChanged = manual.has(command.row) !== hiding;
    if (hiding) manual.add(command.row);
    else manual.delete(command.row);
    filterVisibility = Object.freeze({ ...visibility, manual });
    nextRow.hidden = hiding || filterVisibility.excluded.has(command.row);
  }
  if (!manualChanged && JSON.stringify(previous ?? base) === JSON.stringify(nextRow)) {
    return visibility ? Object.freeze({ ...noChange(ast), validateMaterialization: true }) : noChange(ast);
  }

  const rows = worksheet.rows.filter(({ index }) => index !== command.row);
  const hasCells = worksheet.cells.some(({ row }) => row === command.row);
  if (hasCells || rowHasProperties(nextRow)) rows.push(Object.freeze(nextRow));
  rows.sort((left, right) => left.index - right.index);
  const worksheets = new Map(ast.worksheets);
  const nodeId = `xlsx:row:${sheet.id}:${command.row}`;
  worksheets.set(sheet.id, Object.freeze({
    ...worksheet,
    ...(filterVisibility ? { filterVisibility } : {}),
    rows: Object.freeze(rows),
    format: worksheetFormatWithOutlineCaches(worksheet, rows, worksheet.columnRanges),
    meta: dirtyMeta(worksheet.meta),
  }));
  const editMap = new Map(ast.rowEdits.map((edit) => [`${edit.sheetId}\0${edit.row}`, edit]));
  const pending = editMap.get(`${sheet.id}\0${command.row}`);
  editMap.set(`${sheet.id}\0${command.row}`, Object.freeze({
    ...pending, ...structuredClone(command), ...(visibility ? { hidden: nextRow.hidden || null } : {}),
  }));
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  dirtyNodeIds.add(nodeId);
  const rootMeta = dirtyMeta(ast.meta);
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
      customHeight: previous?.customHeight ?? null,
      outlineLevel: previous?.outlineLevel ?? null,
      collapsed: previous?.collapsed ?? null,
      thickTop: previous?.thickTop ?? null,
      thickBottom: previous?.thickBottom ?? null,
      phonetic: previous?.phonetic ?? null,
      dyDescent: previous?.dyDescent ?? null,
    }),
  });
}

function defaultWorksheetRow(sheetId, index) {
  return Object.freeze({
    id: `${sheetId}:row:${index}`, index, spans: Object.freeze([]), customFormat: false, hidden: false,
    customHeight: false, outlineLevel: 0, collapsed: false, thickTop: false, thickBottom: false, phonetic: false,
  });
}

function applyFilterColumnMutation(ast, command) {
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
    let index = styles.findIndex(item => xlsxFilterRgb(item,cellColor) === xlsxFilterRgb(style,cellColor));
    if (index < 0) {
      index = styles.length;
      styles = Object.freeze([...styles,style]);
      styleEdit = Object.freeze({ index,style });
    }
    command = { ...command, criteria: { kind:'color',cellColor,differentialFormatId:index } };
  }
  const edit = normalizeXlsxFilterColumn(command, sheet);
  if (edit.criteria?.kind === 'color' && !styles[edit.criteria.differentialFormatId])
    throw new Error('筛选引用的颜色样式不存在');
  const autoFilter = updateXlsxFilterColumn(sheet.autoFilter, edit, sheetId);
  if (autoFilter === sheet.autoFilter) return Object.freeze({ ...noChange(ast), validateMaterialization: true });
  const filterVisibility = nextXlsxFilterVisibility(sheet, autoFilter, ast.sharedStrings, styles);
  const sourceRows = new Map(sheet.rows.map(row => [row.index, row]));
  const materialized = new Set(sheet.cells.map(cell => cell.row));
  const editedRows = new Map(ast.rowEdits.map(row => [`${row.sheetId}\0${row.row}`, row]));
  const rows = new Map(sourceRows);
  const filterNode = `xlsx:autofilter:${sheetId}`;
  const changedNodeIds = [filterNode];
  const structuralChanges = [Object.freeze({
    kind: 'property', nodeId: filterNode, property: 'autoFilter', before: sheet.autoFilter, after: autoFilter,
  })];
  for (const index of new Set([...sourceRows.keys(), ...filterVisibility.excluded])) {
    const previous = sourceRows.get(index);
    const hidden = filterVisibility.manual.has(index) || filterVisibility.excluded.has(index);
    if ((previous?.hidden ?? false) === hidden) continue;
    const row = Object.freeze({ ...(previous ?? defaultWorksheetRow(sheetId, index)), hidden });
    if (rowHasProperties(row) || materialized.has(index)) rows.set(index, row);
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
  const rootMeta = dirtyMeta(ast.meta);
  const database = sheet.autoFilter?.reference !== edit.reference && ast.workbook.definedNames.find(name =>
    name.scope.sheetId === sheetId && name.name.toLowerCase() === '_xlnm._filterdatabase');
  const databaseFormula = database && `'${sheet.name.replaceAll("'", "''")}'!${edit.reference.replace(/([A-Z]+)([0-9]+)/gu, '$$$1$$$2')}`;
  const workbook = Object.freeze({
    ...ast.workbook, meta: rootMeta,
    ...(database ? { definedNames: Object.freeze(ast.workbook.definedNames.map(name =>
      name === database ? Object.freeze({ ...name, formula: databaseFormula }) : name)) } : {}),
  });
  const worksheets = new Map(ast.worksheets);
  worksheets.set(sheetId, Object.freeze({
    ...sheet, autoFilter, filterVisibility, rows: Object.freeze([...rows.values()].sort((left, right) => left.index - right.index)),
    properties: Object.freeze({ ...sheet.properties, filterMode: autoFilter.columns.some(column => column.criteria) }),
    meta: dirtyMeta(sheet.meta),
  }));
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta: rootMeta, workbook, worksheets,
      conditionalStyles: styles,
      ...(styleEdit ? { differentialStyleEdits: Object.freeze([...ast.differentialStyleEdits,styleEdit]) } : {}),
      rowEdits: Object.freeze([...editedRows.values()]),
      filterEdits: Object.freeze([...ast.filterEdits, Object.freeze({
        ...edit, sheetId, ...(database ? { database: { name: database.name, formula: databaseFormula } } : {}),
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

function rowHasProperties(row) {
  return row.styleIndex !== undefined || row.height !== undefined || row.dyDescent !== undefined
    || row.customFormat || row.hidden || row.customHeight || row.outlineLevel > 0
    || row.collapsed || row.thickTop || row.thickBottom || row.phonetic;
}

function worksheetFormatWithOutlineCaches(worksheet, rows, columnRanges) {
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

export function assertXlsxWorkbookAst(ast) {
  if (!ast || ast.kind !== XLSX_WORKBOOK_AST_KIND || !ast.workbook || !(ast.worksheets instanceof Map)) {
    throw new TypeError('XLSX workbook AST is invalid');
  }
}

function applyCellMutation(ast, mutation) {
  const sheet = ast.workbook.sheets.find(({ id, name }) => id === mutation.sheet || name === mutation.sheet);
  if (!sheet) throw new Error(`XLSX worksheet was not found: ${mutation.sheet}`);
  if (sheet.kind !== 'worksheet') throw new Error(`XLSX ${sheet.kind} ${sheet.name} does not expose an editable cell grid`);
  const worksheet = ast.worksheets.get(sheet.id);
  if (worksheet?.opaqueSource) {
    const diagnosis = ast.parseDiagnostics.find(({ partPath }) => partPath === sheet.partPath);
    throw new Error(`XLSX worksheet ${sheet.name} cannot be edited: ${diagnosis?.message ?? 'unreadable source'}`);
  }
  const reference = parseXlsxCellReference(mutation.cell);
  const mergedRange = mergedRangeCoveringCell(worksheet, reference.row, reference.column);
  if (mergedRange && mutation.cell !== mergedRange.topLeftCell) {
    throw new Error(`XLSX cell ${mutation.cell} is covered by merged range ${mergedRange.reference}`);
  }
  const previous = worksheet.cells.find(({ reference: candidate }) => candidate === mutation.cell);
  const cellIdentity = { id: `${sheet.id}:cell:${mutation.cell}`, reference: mutation.cell, row: reference.row, column: reference.column };
  const metadata = ast.metadataCatalog ? planXlsxScalarMetadata(ast, sheet.id, previous, cellIdentity, mutation.content, mutation.formula) : undefined;
  const content = metadata?.content ?? mutation.content;
  const nextSemantic = semanticCell(sheet.id, mutation.cell, reference, content, mutation.formula, metadata?.cells?.get(mutation.cell) ?? previous);
  if (!metadata?.write && sameCell(previous, nextSemantic)) return noChange(ast);
  const cells = worksheet.cells.filter(({ reference: candidate }) => candidate !== mutation.cell);
  if (nextSemantic) cells.push(nextSemantic);
  cells.sort((left, right) => left.row - right.row || left.column - right.column);
  const nodeId = `xlsx:cell:${sheet.id}:${mutation.cell}`;
  const worksheets = new Map(ast.worksheets);
  worksheets.set(sheet.id, Object.freeze({
    ...worksheet,
    cells: Object.freeze(cells),
    meta: dirtyMeta(worksheet.meta),
  }));
  const metadataPlan = ast.metadataCatalog ? metadata?.write ?? { additions: [], patches: [] } : undefined;
  const edit = Object.freeze(mutation.materializeKind === 'sheet.setCell' && content === mutation.content ? {
    kind: 'sheet.setCell', sheet: sheet.id, cell: mutation.cell, value: mutation.value,
    ...(metadataPlan ? { metadataPlan } : {}),
    ...(mutation.formula === undefined ? {} : { formula: mutation.formula }),
  } : {
    kind: 'sheet.setTypedCell', sheetId: sheet.id, cell: mutation.cell, content,
    ...(metadataPlan ? { metadataPlan } : {}),
    ...(mutation.formula === undefined ? {} : { formula: mutation.formula }),
  });
  const boundary = ast.gridEdits.findLastIndex(({ kind }) => ['sheet.mergeCells','sheet.unmergeCells','sheet.compactDataRows','sheet.appendRecordGrid','sheet.writeAnalysisCells'].includes(kind));
  const gridEdits = ast.gridEdits.filter((item, index) => ast.metadataCatalog || index <= boundary
    || (item.sheetId ?? item.sheet) !== sheet.id || item.cell !== mutation.cell);
  gridEdits.push(edit);
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  dirtyNodeIds.add(nodeId);
  const rootMeta = dirtyMeta(ast.meta);
  const next = Object.freeze({
    ...ast,
    meta: rootMeta,
    workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
    worksheets,
    metadataCatalog: metadata?.catalog ?? ast.metadataCatalog,
    preview: updatePreviewCell(ast, worksheet, sheet.id, mutation.cell, reference, content, mutation.formula, nextSemantic),
    dirtyNodeIds: Object.freeze([...dirtyNodeIds]),
    gridEdits: Object.freeze(gridEdits),
    formulaCacheEdits: Object.freeze(ast.formulaCacheEdits.filter(edit => edit.sheetId !== sheet.id || edit.reference !== mutation.cell)),
  });
  return Object.freeze({
    ast: next,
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

function cellMutations(command) {
  if (command.kind === 'sheet.setTypedCell') {
    return [normalizeMutation(command.sheetId, command.cell, command.content, command.formula, 'sheet.setTypedCell')];
  }
  if (command.kind === 'sheet.setCell') {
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

function normalizeMutation(sheet, cell, content, formula, materializeKind, value) {
  if (typeof sheet !== 'string' || !sheet) throw new TypeError('XLSX sheet identity must be non-empty text');
  parseXlsxCellReference(cell);
  if (!content || typeof content !== 'object' || Array.isArray(content) || typeof content.kind !== 'string') {
    throw new TypeError('XLSX typed cell content is required');
  }
  return Object.freeze({
    sheet, cell, content: deepFreeze(structuredClone(content)), materializeKind,
    ...(materializeKind === 'sheet.setCell' ? { value } : {}),
    ...(formula === undefined ? {} : { formula: deepFreeze(structuredClone(formula)) }),
  });
}

function typedContent(value, formula) {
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

function semanticCell(sheetId, address, reference, content, formula, previous) {
  if (content.kind === 'blank' && formula === undefined && !previous?.metadata && previous?.styleIndex === undefined && !previous?.phonetic) return undefined;
  const { content: _content, formula: _formula, ...unchanged } = previous ?? {};
  return Object.freeze({
    ...unchanged,
    id: `${sheetId}:cell:${address}`,
    reference: address,
    row: reference.row,
    column: reference.column,
    storageType: storageType(content),
    ...(content.kind === 'blank' ? {} : { content }),
    ...(formula === undefined ? {} : { formula }),
  });
}

function updatePreviewCell(ast, worksheet, sheetId, address, reference, content, formula, nextSemantic) {
  const preview = ast.preview;
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map((sheet) => {
    if (sheet.id !== sheetId) return sheet;
    const rows = sheet.rows.map((row) => ({ ...row, cells: [...row.cells] }));
    let row = rows.find(({ index }) => index === reference.row);
    const rich = nextSemantic?.metadata?.richValue;
    const visible = rich || content.kind !== 'blank' || formula !== undefined;
    if (!row && visible) {
      row = { index: reference.row, cells: [] };
      rows.push(row);
      rows.sort((left, right) => left.index - right.index);
    }
    if (row) {
      const previous = row.cells.find(({ ref }) => ref === address);
      row.cells = row.cells.filter(({ ref }) => ref !== address);
      if (visible) {
        const raw = xlsxNumberFormatSource({ content }, ast.sharedStrings);
        const baseValue = raw ?? previewValue(content);
        const value = rich ? rich.displayText ?? fallbackText(rich) ?? baseValue : baseValue;
        const { dataType: _previousType, richText: _previousRich, textKind: _previousKind, ...old } = previous ?? {};
        const style = worksheet.cellPresentations.get(address)?.resolvedStyle;
        const edited = {
          ...old, ref: address, row: reference.row, column: reference.column, value,
          ...previewTextDetails(nextSemantic, ast.sharedStrings, worksheet.phoneticProperties, ast.textResources),
          ...(old.style === undefined && style ? { style: previewCellStyle(style) } : {}),
          ...(rich ? { dataType: previewDataType(rich, sheet.showDataTypeIcons ?? true) } : {}),
          rawValue: rawPreviewValue(content),
          ...(formula?.text ? { formula: formula.text, formulaBarValue: `=${formula.text}` } : { formula: undefined, formulaBarValue: String(value ?? '') }),
        };
        row.cells.push(!rich && raw !== undefined && style && style.numberFormat.code !== 'General'
          ? applyXlsxNumberFormatToPreviewCell(edited, raw, style.numberFormat.code, ast.workbook.properties.dateSystem, style)
          : edited);
        row.cells.sort((left, right) => left.column - right.column);
      }
    }
    return Object.freeze({ ...sheet, rows: Object.freeze(rows.map((item) => Object.freeze({ ...item, cells: Object.freeze(item.cells) }))) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function previewValue(content) {
  if (content.kind === 'boolean') return content.value ? 'TRUE' : 'FALSE';
  if (content.kind === 'inlineString') return content.value?.text ?? '';
  if (content.kind === 'blank') return '';
  return content.value ?? '';
}

function rawPreviewValue(content) {
  if (content.kind === 'blank') return '';
  if (content.kind === 'inlineString') return content.value?.text ?? '';
  if (content.kind === 'boolean') return content.value ? '1' : '0';
  return String(content.value ?? '');
}

function minimalPreview(filePath, workbook) {
  return {
    kind: 'office',
    path: filePath,
    format: 'xlsx',
    officeKind: 'spreadsheet',
    title: filePath.split(/[\\/]/u).at(-1) ?? filePath,
    warnings: ['Some workbook structures could not be projected and remain preserved in source backing.'],
    resources: {},
    workbook: {
      sheets: workbook.sheets.map((sheet) => ({
        id: sheet.id, sheetId: sheet.sheetId, name: sheet.name, position: sheet.position,
        state: sheet.state, partPath: sheet.partPath, maxRow: 0, maxColumn: 0, rows: [],
      })),
      formulaFunctions: [],
      advancedData: workbook.advancedData,
      connections: workbook.connections,
      pivotCaches: workbook.pivotCaches,
      externalReferences: workbook.externalReferences,
      extensions: workbook.extensions,
    },
  };
}

function storageType(content) {
  return ({ inlineString: 'inlineStr', boolean: 'b', sharedString: 's', error: 'e', formulaString: 'str', date: 'd' })[content.kind] ?? 'n';
}

function sameCell(left, right) {
  return JSON.stringify(left?.content) === JSON.stringify(right?.content)
    && JSON.stringify(left?.formula) === JSON.stringify(right?.formula);
}

function cellReference(row, column) {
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

function nodeMeta(nodeId, locator) {
  return createNodeMeta({ nodeId, sourceAnchor: { containerId: 'xlsx-package', locator }, dirtyState: 'clean', extensionSlots: [] });
}

function dirtyMeta(meta) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function deepFreeze(value) {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  for (const nested of Object.values(value)) deepFreeze(nested);
  return Object.freeze(value);
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}


function freezePreview(preview) {
  return deepFreeze(preview);
}
