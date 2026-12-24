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
import type { XlsxWorkbookResourceEdit, XlsxWorkbookStructureEdit, XlsxDefinedNameEdit, XlsxCellValue, XlsxMoveCellEdit, XlsxCellPasteKind, XlsxWorksheetEdit } from './spreadsheetTypes.js';
import { applyXlsxWorksheetEdit } from './editor.js';
import { applyXlsxWorkbookPropertiesEdit, applyXlsxWorkbookViewEdit, applyXlsxCalculationPropertiesEdit, applyXlsxWorkbookSecurityEdit, parseXlsxWorkbookModel } from './workbookModel.js';
import { applyXlsxWorkbookStructureEdit } from './workbookEditor.js';
import { applyXlsxChartDashboardEdit } from './chartDashboardEditor.js';
import { importXlsxWorksheetCopy } from './worksheetTransfer.js';
import { applyXlsxDefinedNameEdit } from './definedNameEditor.js';
import { deleteXlsxCalculationChain, invalidateXlsxCalculationChain, rebuildXlsxCalculationChain } from './calculationChain.js';
import { applyXlsxWorkbookResourceEdit } from './workbookResourceEditor.js';
import { applyXlsxWorksheetBackground } from './worksheetBackground.js';
import { applyXlsxWorksheetPropertiesEdit, applyXlsxWorksheetTabColorEdit, applyXlsxWorksheetViewStateEdit } from './worksheetViewEditor.js';
import { queryColumnWidths } from './localQuery.js';
import { applyXlsxWorksheetColumnPropertiesEdits, applyXlsxWorksheetColumnPropertiesEdit, applyXlsxWorksheetFormatPropertiesEdit, applyXlsxWorksheetRowPropertiesEdit } from './worksheetDimensionEditor.js';
import { applyXlsxWorksheetCellPropertiesEdit, applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
import { applyXlsxSharedStringCellEdit, compactXlsxSharedStrings } from './sharedStrings.js';
import { applyXlsxInsertCellImageEdit, applyXlsxWorksheetRichValueEdit } from './richValueEditor.js';
import { applyXlsxCopyCellEdit } from './cellTransferEditor.js';
import { applyXlsxRangeMove } from './rangeMove.js';
import { applyXlsxRangeCopy } from './rangeCopy.js';
import { applyXlsxMergeCellsEdit, applyXlsxUnmergeCellsEdit } from './mergedCellEditor.js';
import { applyXlsxDeleteHyperlinkEdit, applyXlsxSetHyperlinkEdit } from './hyperlinkEditor.js';
import { applyXlsxDeleteCommentEdit, applyXlsxSetCommentEdit, applyXlsxSetCommentLayoutEdit } from './commentEditor.js';
import { applyXlsxDeleteDataValidationEdit, applyXlsxSetDataValidationEdit } from './dataValidationEditor.js';
import { applyXlsxDeleteConditionalFormattingRuleEdit, applyXlsxSetConditionalFormattingRuleEdit } from './conditionalFormattingEditor.js';
import { applyXlsxDeleteSparklineGroupEdit, applyXlsxInsertSparklineEdit, applyXlsxSetSparklineGroupEdit, applyXlsxSetSparklineTypeEdit } from './sparklineEditor.js';
import { applyXlsxGridAxisMutationEdit } from './gridAxisEditor.js';
import { applyXlsxCellAxisEdit } from './cellAxisEditor.js';
import { applyXlsxWorksheetPhoneticPropertiesEdit } from './worksheetPhoneticEditor.js';
import { applyXlsxWorksheetPrintSettingsEdit } from './worksheetPrint.js';
import { applyXlsxSetWorksheetProtectionEdit, applyXlsxSetProtectedRangesEdit, applyXlsxSetScenariosEdit, applyXlsxSetCellWatchesEdit, applyXlsxSetIgnoredErrorsEdit } from './worksheetReviewEditor.js';
import { applyXlsxSetAutoFilterEdit, applyXlsxSetSortStateEdit } from './filterEditor.js';
import { applyXlsxSetCustomSheetViewsEdit } from './customSheetViewEditor.js';
import { applyXlsxSetWorksheetCustomPropertiesEdit } from './customPropertyEditor.js';
import { applyXlsxSetSmartTagRegistryEdit, applyXlsxSetWorksheetSmartTagsEdit } from './smartTagEditor.js';
import { applyXlsxSetWebPublishItemsEdit } from './webPublishEditor.js';
import { applyXlsxRangeStyleEdit } from './styleEditor.js';
import { recalculateXlsxWorkbook } from './calculationEditor.js';
import { applyXlsxFilterRangeEdit, applyXlsxRemoveDuplicatesEdit, applyXlsxSortRangeEdit, applyXlsxTextToColumnsEdit, dataToolAst } from './dataToolsEditor.js';
import { checkDelimitedTarget, delimitedTarget } from '../ast/delimitedTarget.js';
import { addLocalQuery, applyXlsxAddTableEdit, applyXlsxDeleteTableEdit, applyXlsxUpdateTableEdit } from './tableEditor.js';
import { applyXlsxAddAttachmentEdit, applyXlsxAddCameraEdit, applyXlsxAddChartEdit, applyXlsxAddCheckboxEdit, applyXlsxAddImageEdit, applyXlsxChartPresentationEdit, applyXlsxCopyChartEdit, applyXlsxCreatePivotChartEdit, applyXlsxDeleteDrawingEdit, applyXlsxMoveChartToSheetEdit,
    applyXlsxSetChartCategoryAxisEdit, applyXlsxSetChartTrendlineEdit, applyXlsxSetChartTypeEdit, applyXlsxSetDrawingAnchorEdit,
    applyXlsxUpdateChartSeriesEdit, applyXlsxInsertDrawingShapeEdit, applyXlsxRefreshChartCachesEdit, applyXlsxRefreshWorksheetChartsEdit,
    applyXlsxReplaceDrawingImageEdit, applyXlsxSetShapeTextEdit, applyXlsxSetDrawingAlternativeTextEdit, applyXlsxSetDrawingCropEdit, applyXlsxSetDrawingRotationEdit, applyXlsxDrawingAppearance, applyXlsxGroupDrawings } from './spreadsheetDrawingEditor.js';
import { applyXlsxAddThreadedCommentEdit, applyXlsxDeleteThreadedCommentEdit, applyXlsxSetThreadedCommentTextEdit, applyXlsxSetThreadedCommentDoneEdit } from './threadedCommentEditor.js';
import { disableXlsxExternalRefresh } from './advancedDataEditor.js';
import { applyXlsxAutoFitColumnsEdit, applyXlsxAutoFitRowsEdit } from './layoutMetrics.js';
import { applyXlsxWorksheetOutline } from './worksheetOutline.js';
import { setXlsxCellCheckbox } from './cellControls.js';
import { deleteXlsxFormControl,editXlsxCheckbox } from './worksheetFormControls.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';

import { isList } from './array.js';

type EntryMap = Map<string, Uint8Array>;
export type ControlCell = NonNullable<ReturnType<typeof editXlsxCheckbox>>;
type Control = Parameters<typeof editXlsxCheckbox>[1];
export type FormEdit = Control & {kind:'sheet.deleteFormControl'|'sheet.setFormControlProperties'|'sheet.setFormControlValue'|'sheet.setFormControlLink'|'sheet.setFormCheckboxState'};
export type SourceOptions = {
    stageFormCell?: (cell: ControlCell) => void;
    workbookName?: string;
    signal?: AbortSignal;
    formulaEnvironment?: import('./spreadsheetTypes.js').CalculationContext;
    layoutMetrics?: import('./layoutMetrics.js').LayoutMetrics;
    maxMeasuredCells?: number;
};
type RangeTransfer = {
    sourceSheetId:string; destinationSheetId:string; destinationCell:string; range:string;
    paste?:XlsxCellPasteKind|'column-widths'|'comments'; transpose?:boolean; skipBlanks?:boolean;
};
type ImportSheet = {
    name:string; values:readonly (readonly XlsxCellValue[])[];
    dateFormat?:{ranges:readonly string[];numberFormat:string};
    localQuery?:Parameters<typeof addLocalQuery>[1];
};
type AxisChange = {sheetId:string;count:number};
type Move = {before:number;overwrite?:boolean};
type WorkbookOperation = XlsxWorkbookResourceEdit | XlsxWorkbookStructureEdit | XlsxDefinedNameEdit;
type WorkbookPayload<T extends WorkbookOperation['kind']> = Omit<Extract<WorkbookOperation,{kind:T}>,'kind'>;
type Payloads = {
    'workbook.setConnection': WorkbookPayload<'setConnection'>;
    'workbook.removeConnection': WorkbookPayload<'removeConnection'>;
    'workbook.setPivotCache': WorkbookPayload<'setPivotCache'>;
    'workbook.removePivotCache': WorkbookPayload<'removePivotCache'>;
    'workbook.removeExternalReference': WorkbookPayload<'removeExternalReference'>;
    'workbook.setWebPublishing': WorkbookPayload<'setWebPublishing'>;
    'workbook.upsertCustomView': WorkbookPayload<'upsertCustomView'>;
    'workbook.deleteCustomView': WorkbookPayload<'deleteCustomView'>;
    'workbook.setSecurity': Parameters<typeof applyXlsxWorkbookSecurityEdit>[1];
    'workbook.rebuildCalculationChain': object;
    'workbook.deleteCalculationChain': object;
    'workbook.recalculate': object;
    'workbook.disableExternalRefresh': object;
    'sheet.setRangeStyle': Parameters<typeof applyXlsxRangeStyleEdit>[1] & {sheetId:string;range:string};
    'sheet.autoFitColumns': import('./layoutMetrics.js').AutoFitEdit;
    'sheet.autoFitRows': import('./layoutMetrics.js').AutoFitEdit;
    'workbook.setCalculation': Parameters<typeof applyXlsxCalculationPropertiesEdit>[1];
    'workbook.upsertDefinedName': WorkbookPayload<'upsertDefinedName'>;
    'workbook.deleteDefinedName': WorkbookPayload<'deleteDefinedName'>;
    'workbook.addSheet': WorkbookPayload<'addSheet'>;
    'workbook.createChartDashboard': {sheetId:string;range:string;name:string;chartType?:'bar'|'line';snapshot?:string};
    'workbook.importDelimitedSheet': ImportSheet;
    'workbook.renameSheet': WorkbookPayload<'renameSheet'>;
    'workbook.copySheet': WorkbookPayload<'copySheet'>;
    'workbook.moveSheet': WorkbookPayload<'moveSheet'>;
    'workbook.setSheetState': WorkbookPayload<'setSheetState'>;
    'workbook.deleteSheet': WorkbookPayload<'deleteSheet'>;
    'workbook.setProperties': Parameters<typeof applyXlsxWorkbookPropertiesEdit>[1];
    'workbook.setView': Parameters<typeof applyXlsxWorkbookViewEdit>[1];
    'workbook.importWorksheet': Parameters<typeof importXlsxWorksheetCopy>[1];
    'sheet.setProperties': Parameters<typeof applyXlsxWorksheetPropertiesEdit>[1];
    'sheet.setBackgroundImage': {sheetId:string;image:{mimeType:string;dataBase64:string}|null};
    'sheet.setPhoneticProperties': Parameters<typeof applyXlsxWorksheetPhoneticPropertiesEdit>[1];
    'sheet.setPrintSettings': Parameters<typeof applyXlsxWorksheetPrintSettingsEdit>[1];
    'sheet.setProtection': Parameters<typeof applyXlsxSetWorksheetProtectionEdit>[1];
    'sheet.setProtectedRanges': Parameters<typeof applyXlsxSetProtectedRangesEdit>[1];
    'sheet.setScenarios': Parameters<typeof applyXlsxSetScenariosEdit>[1];
    'sheet.setCellWatches': Parameters<typeof applyXlsxSetCellWatchesEdit>[1];
    'sheet.setIgnoredErrors': Parameters<typeof applyXlsxSetIgnoredErrorsEdit>[1];
    'sheet.setAutoFilter': Parameters<typeof applyXlsxSetAutoFilterEdit>[1];
    'sheet.setSortState': Parameters<typeof applyXlsxSetSortStateEdit>[1];
    'sheet.setCustomViews': Parameters<typeof applyXlsxSetCustomSheetViewsEdit>[1];
    'sheet.setCustomProperties': Parameters<typeof applyXlsxSetWorksheetCustomPropertiesEdit>[1];
    'workbook.setSmartTagRegistry': Parameters<typeof applyXlsxSetSmartTagRegistryEdit>[1];
    'sheet.setSmartTags': Parameters<typeof applyXlsxSetWorksheetSmartTagsEdit>[1];
    'sheet.setWebPublishItems': Parameters<typeof applyXlsxSetWebPublishItemsEdit>[1];
    'sheet.setViewState': Parameters<typeof applyXlsxWorksheetViewStateEdit>[1];
    'sheet.setFormatProperties': Parameters<typeof applyXlsxWorksheetFormatPropertiesEdit>[1];
    'sheet.setColumnProperties': Parameters<typeof applyXlsxWorksheetColumnPropertiesEdit>[1];
    'sheet.setTabColor': Parameters<typeof applyXlsxWorksheetTabColorEdit>[1];
    'sheet.setOutline': {sheetId:string;axis:'column'|'row';action:'group'|'ungroup'|'expand'|'collapse'|'showLevel'|'clear';first?:number;last?:number;level?:number};
    'sheet.setRowProperties': Parameters<typeof applyXlsxWorksheetRowPropertiesEdit>[1];
    'sheet.setCellProperties': Parameters<typeof applyXlsxWorksheetCellPropertiesEdit>[1];
    'sheet.unmergeCells': Parameters<typeof applyXlsxUnmergeCellsEdit>[1];
    'sheet.setHyperlink': Parameters<typeof applyXlsxSetHyperlinkEdit>[1];
    'sheet.deleteHyperlink': Parameters<typeof applyXlsxDeleteHyperlinkEdit>[1];
    'sheet.setComment': Parameters<typeof applyXlsxSetCommentEdit>[1];
    'sheet.setCommentLayout': Parameters<typeof applyXlsxSetCommentLayoutEdit>[1];
    'sheet.deleteComment': Parameters<typeof applyXlsxDeleteCommentEdit>[1];
    'sheet.setDataValidation': Parameters<typeof applyXlsxSetDataValidationEdit>[1];
    'sheet.deleteDataValidation': Parameters<typeof applyXlsxDeleteDataValidationEdit>[1];
    'sheet.setConditionalFormattingRule': import('./spreadsheetTypes.js').XlsxSetConditionalFormattingRuleEdit & {
        format?:{bold?:boolean;italic?:boolean;strike?:boolean;fill?:string;color?:string;underline?:'none'|'single'|'double'};
    };
    'sheet.deleteConditionalFormattingRule': Parameters<typeof applyXlsxDeleteConditionalFormattingRuleEdit>[1];
    'sheet.setSparklineGroup': Parameters<typeof applyXlsxSetSparklineGroupEdit>[1];
    'sheet.insertSparkline': Parameters<typeof applyXlsxInsertSparklineEdit>[1];
    'sheet.setSparklineType': Parameters<typeof applyXlsxSetSparklineTypeEdit>[1];
    'sheet.deleteSparklineGroup': Parameters<typeof applyXlsxDeleteSparklineGroupEdit>[1];
    'sheet.setTypedCell': Parameters<typeof applyXlsxWorksheetTypedCellEdit>[1] & {richTextEdits?:Parameters<typeof import('./richText.js').editXlsxRichString>[1]};
    'sheet.setSharedString': Parameters<typeof applyXlsxSharedStringCellEdit>[1];
    'sheet.setRichValue': Parameters<typeof applyXlsxWorksheetRichValueEdit>[1];
    'sheet.copyCell': Parameters<typeof applyXlsxCopyCellEdit>[1];
    'sheet.moveCell': XlsxMoveCellEdit;
    'sheet.moveRange': RangeTransfer;
    'sheet.copyRange': RangeTransfer;
    'sheet.insertCells': {sheetId:string;range:string;direction:'down'|'right'};
    'sheet.deleteCells': {sheetId:string;range:string;direction:'up'|'left'};
    'sheet.mergeCells': Parameters<typeof applyXlsxMergeCellsEdit>[1];
    'sheet.insertRows': AxisChange & {beforeRow:number};
    'sheet.deleteRows': AxisChange & {startRow:number};
    'sheet.insertColumns': AxisChange & {beforeColumn:number};
    'sheet.deleteColumns': AxisChange & {startColumn:number};
    'sheet.moveRows': AxisChange & {startRow:number} & Move;
    'sheet.moveColumns': AxisChange & {startColumn:number} & Move;
    'workbook.compactSharedStrings': object;
    'sheet.setCell': Omit<Extract<XlsxWorksheetEdit,{kind:'setCell'}>,'kind'> & {richTextEdits?:Parameters<typeof import('./richText.js').editXlsxRichString>[1]};
    'sheet.setRange': Omit<Extract<XlsxWorksheetEdit,{kind:'setRange'}>,'kind'> & {delimitedTarget?: Parameters<typeof checkDelimitedTarget>[1];queryRefresh?:Parameters<typeof import('../ast/queryRefresh.js').projectQueryRefresh>[1]['queryRefresh']};
    'sheet.sortRange': Parameters<typeof applyXlsxSortRangeEdit>[1];
    'sheet.filterRange': Parameters<typeof applyXlsxFilterRangeEdit>[1];
    'sheet.removeDuplicates': Parameters<typeof applyXlsxRemoveDuplicatesEdit>[1];
    'sheet.textToColumns': Parameters<typeof applyXlsxTextToColumnsEdit>[1];
    'sheet.addTable': Parameters<typeof applyXlsxAddTableEdit>[1];
    'sheet.updateTable': Parameters<typeof applyXlsxUpdateTableEdit>[1];
    'sheet.deleteTable': Parameters<typeof applyXlsxDeleteTableEdit>[1];
    'sheet.insertCellImage': Parameters<typeof applyXlsxInsertCellImageEdit>[1];
    'sheet.addImage': Parameters<typeof applyXlsxAddImageEdit>[1];
    'sheet.addFileAttachment': Parameters<typeof applyXlsxAddAttachmentEdit>[1];
    'sheet.addCamera': Parameters<typeof applyXlsxAddCameraEdit>[1];
    'sheet.addFormControl': Parameters<typeof applyXlsxAddCheckboxEdit>[1];
    'sheet.setCellCheckbox': Parameters<typeof setXlsxCellCheckbox>[1];
    'sheet.addFormCheckbox': Parameters<typeof applyXlsxAddCheckboxEdit>[1];
    'sheet.deleteFormControl': Control;
    'sheet.setFormControlProperties': Control;
    'sheet.setFormControlValue': Control;
    'sheet.setFormControlLink': Control;
    'sheet.setFormCheckboxState': Control;
    'sheet.addShape': Parameters<typeof applyXlsxInsertDrawingShapeEdit>[1];
    'sheet.addTextBox': Parameters<typeof applyXlsxInsertDrawingShapeEdit>[1];
    'sheet.addWordArt': Parameters<typeof applyXlsxInsertDrawingShapeEdit>[1];
    'sheet.replaceDrawingImage': Parameters<typeof applyXlsxReplaceDrawingImageEdit>[1];
    'sheet.setShapeText': Parameters<typeof applyXlsxSetShapeTextEdit>[1];
    'sheet.setDrawingAlternativeText': Parameters<typeof applyXlsxSetDrawingAlternativeTextEdit>[1];
    'sheet.addChart': Parameters<typeof applyXlsxAddChartEdit>[1];
    'sheet.moveChartToSheet': Parameters<typeof applyXlsxMoveChartToSheetEdit>[1];
    'sheet.copyChart': Parameters<typeof applyXlsxCopyChartEdit>[1];
    'sheet.createPivotChart': Parameters<typeof applyXlsxCreatePivotChartEdit>[1];
    'sheet.updateChartSeries': Parameters<typeof applyXlsxUpdateChartSeriesEdit>[1];
    'sheet.refreshChartCaches': Parameters<typeof applyXlsxRefreshChartCachesEdit>[1];
    'sheet.refreshWorksheetCharts': Parameters<typeof applyXlsxRefreshWorksheetChartsEdit>[1];
    'sheet.setChartType': Parameters<typeof applyXlsxSetChartTypeEdit>[1];
    'sheet.setChartCategoryAxis': Parameters<typeof applyXlsxSetChartCategoryAxisEdit>[1];
    'sheet.setChartTrendline': Parameters<typeof applyXlsxSetChartTrendlineEdit>[1];
    'sheet.setChartSecondaryAxis': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartAxisScale': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartLegend': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartTitle': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartDisplay': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartSource': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartElements': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartAppearance': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartSelection': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartDataLabels': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setChartErrorBars': Parameters<typeof applyXlsxChartPresentationEdit>[1];
    'sheet.setDrawingAnchor': Parameters<typeof applyXlsxSetDrawingAnchorEdit>[1];
    'sheet.groupDrawings': Parameters<typeof applyXlsxGroupDrawings>[1];
    'sheet.setDrawingAppearance': Parameters<typeof applyXlsxDrawingAppearance>[1];
    'sheet.setDrawingRotation': Parameters<typeof applyXlsxSetDrawingRotationEdit>[1];
    'sheet.setDrawingCrop': Parameters<typeof applyXlsxSetDrawingCropEdit>[1];
    'sheet.deleteDrawing': Parameters<typeof applyXlsxDeleteDrawingEdit>[1];
    'sheet.addThreadedComment': Parameters<typeof applyXlsxAddThreadedCommentEdit>[1];
    'sheet.deleteThreadedComment': Parameters<typeof applyXlsxDeleteThreadedCommentEdit>[1];
    'sheet.setThreadedCommentText': Parameters<typeof applyXlsxSetThreadedCommentTextEdit>[1];
    'sheet.setThreadedCommentDone': Parameters<typeof applyXlsxSetThreadedCommentDoneEdit>[1];
};
export type SourceKind = keyof Payloads;
export type SourceCommand<K extends SourceKind = SourceKind> = {
    [P in K]: Payloads[P] & {kind:P}
}[K];

function applyFormEdit(entries:EntryMap, edit:FormEdit, options:SourceOptions) {
    const cell=edit.kind==='sheet.deleteFormControl' ? deleteXlsxFormControl(entries,edit,applyXlsxDeleteDrawingEdit)
        : editXlsxCheckbox(entries,edit);
    if (!cell) return;
    if (options.stageFormCell) options.stageFormCell(cell);
    else applyXlsxCommand(entries,cell);
}

function direct<T, R>(handler: (entries:EntryMap, command:T) => R) {
    return (entries:EntryMap, command:T) => handler(entries, command);
}

type Handlers = {
    [K in SourceKind]: (entries:EntryMap, command:SourceCommand<K>, options:SourceOptions) => readonly object[] | readonly string[] | void
};
const handlers:Handlers = {
    'workbook.setConnection': (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'setConnection' }),
    'workbook.removeConnection': (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'removeConnection', connectionId: command.connectionId }),
    'workbook.setPivotCache': (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'setPivotCache' }),
    'workbook.removePivotCache': (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'removePivotCache', cacheId: command.cacheId }),
    'workbook.removeExternalReference': (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'removeExternalReference', externalReferenceId: command.externalReferenceId, ...optionalField('keepValues', command.keepValues), ...optionalField('part', command.part) }),
    'workbook.setWebPublishing': (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'setWebPublishing' }),
    'workbook.upsertCustomView': (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'upsertCustomView' }),
    'workbook.deleteCustomView': (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'deleteCustomView', guid: command.guid }),
    'workbook.setSecurity': direct(applyXlsxWorkbookSecurityEdit),
    'workbook.rebuildCalculationChain': (entries) => rebuildXlsxCalculationChain(entries),
    'workbook.deleteCalculationChain': (entries) => deleteXlsxCalculationChain(entries),
    'workbook.recalculate': (entries, _command, options) => { recalculateXlsxWorkbook(entries, options); },
    'workbook.disableExternalRefresh': (entries) => disableXlsxExternalRefresh(entries),
    'sheet.setRangeStyle': direct(applyXlsxRangeStyleEdit),
    'sheet.autoFitColumns': (entries, command, options) => applyXlsxAutoFitColumnsEdit(entries, command, options),
    'sheet.autoFitRows': (entries, command, options) => applyXlsxAutoFitRowsEdit(entries, command, options),
    'workbook.setCalculation': direct(applyXlsxCalculationPropertiesEdit),
    'workbook.upsertDefinedName': (entries, command) => applyXlsxDefinedNameEdit(entries, {
        kind: 'upsertDefinedName', name: command.name, formula: command.formula, ...optionalField('comment', command.comment),
        ...(command.scopeSheetId !== undefined ? { scopeSheetId: command.scopeSheetId } : {}),
        ...(command.hidden !== undefined ? { hidden: command.hidden } : {}),
    }),
    'workbook.deleteDefinedName': (entries, command) => applyXlsxDefinedNameEdit(entries, {
        kind: 'deleteDefinedName', name: command.name,
        ...(command.scopeSheetId !== undefined ? { scopeSheetId: command.scopeSheetId } : {}),
    }),
    'workbook.addSheet': (entries, command) => applyXlsxWorkbookStructureEdit(entries, {
        kind: 'addSheet', name: command.name, ...(command.position !== undefined ? { position: command.position } : {}),
    }),
    'workbook.createChartDashboard': direct(applyXlsxChartDashboardEdit),
    'workbook.importDelimitedSheet': (entries, command) => {
        const { values } = command;
        const width = isList(values) && isList(values[0]) ? values[0].length : 0;
        if (!width || width > 16_384 || values.length * width > 50_000
            || values.some((row) => !isList(row) || row.length !== width
                || row.some(value => value !== null && !['boolean', 'number', 'string'].includes(typeof value)))) {
            throw new Error('XLSX delimited input must be a rectangular typed grid of 1 to 50,000 cells');
        }
        const format = command.dateFormat;
        if (format !== undefined) {
            if (!format || !isList(format.ranges) || !format.ranges.length || format.ranges.length > width
                || typeof format.numberFormat !== 'string') throw new TypeError('Invalid XLSX import date format');
            for (const range of format.ranges) {
                const bounds = parseXlsxCellRangeReference(range);
                if (bounds.end.column > width || bounds.end.row > values.length) throw new RangeError('XLSX import date format exceeds the imported area');
            }
        }
        const localQuery=command.localQuery;
        if (localQuery?.onlyConnection===true) return addLocalQuery(entries,localQuery);
        const structure = applyXlsxWorkbookStructureEdit(entries, { kind: 'addSheet', name: command.name,
            ...(localQuery!==undefined ? {position:0} : {}) });
        const cells = applyXlsxWorksheetEdit(entries, { kind: 'setRange', sheet: command.name, startCell: 'A1', values });
        if (!format && localQuery===undefined) return [...structure, ...cells];
        const sheet = parseXlsxWorkbookModel(entries).sheets.find((sheet) => sheet.name === command.name);
        const changed=[...structure,...cells];
        if (!sheet) throw new Error('Missing imported worksheet');
        if (format) {
            const [range, ...additionalRanges] = format.ranges;
            if (!range) throw new TypeError('Invalid XLSX import date format');
            changed.push(...applyXlsxRangeStyleEdit(entries,{ sheetId:sheet.id,range,additionalRanges,style:{numberFormat:format.numberFormat} }));
        }
        if (localQuery!==undefined) {
            const header=values[0];
            if (!header?.every((v): v is string => typeof v==='string' && !!v.trim())) throw new Error('查询表需要有效的文本列名。');
            const range='A1:'+formatXlsxCellReference({row:values.length,column:width});
            // Resize only a newly created data sheet. Keep user-configured
            // dimensions when placing an imported table on an existing worksheet.
            changed.push(...applyXlsxWorksheetFormatPropertiesEdit(entries,{sheetId:sheet.id,
                defaultColumnWidth:11.0769230769231,defaultRowHeight:16.8}));
            const edits=queryColumnWidths(values).map((columnWidth,i)=>({sheetId:sheet.id,min:i+1,max:i+1,width:columnWidth}));
            changed.push(...applyXlsxWorksheetColumnPropertiesEdits(entries,edits));
            changed.push(...applyXlsxAddTableEdit(entries,{sheetId:sheet.id,range,columns:header,localQuery}));
        }
        return [...new Set(changed)];
    },
    'workbook.renameSheet': (entries, command, options) => applyXlsxWorkbookStructureEdit(entries, {
        kind: 'renameSheet', sheetId: command.sheetId, name: command.name, ...optionalField('workbookName', options.workbookName),
    }),
    'workbook.copySheet': (entries, command) => applyXlsxWorkbookStructureEdit(entries, {
        kind: 'copySheet', sheetId: command.sheetId, name: command.name,
        ...(command.position !== undefined ? { position: command.position } : {}),
    }),
    'workbook.moveSheet': (entries, command) => applyXlsxWorkbookStructureEdit(entries, { kind: 'moveSheet', sheetId: command.sheetId, position: command.position }),
    'workbook.setSheetState': (entries, command) => applyXlsxWorkbookStructureEdit(entries, { kind: 'setSheetState', sheetId: command.sheetId, state: command.state }),
    'workbook.deleteSheet': (entries, command) => applyXlsxWorkbookStructureEdit(entries, { kind: 'deleteSheet', sheetId: command.sheetId }),
    'workbook.setProperties': (entries, command) => {
        const changed = applyXlsxWorkbookPropertiesEdit(entries, command);
        if (changed.length > 0 && command.dateSystem !== undefined)
            invalidateXlsxCalculationChain(entries);
    },
    'workbook.setView': direct(applyXlsxWorkbookViewEdit),
    'workbook.importWorksheet': direct(importXlsxWorksheetCopy),
    'sheet.setProperties': direct(applyXlsxWorksheetPropertiesEdit),
    'sheet.setBackgroundImage': direct(applyXlsxWorksheetBackground),
    'sheet.setPhoneticProperties': direct(applyXlsxWorksheetPhoneticPropertiesEdit),
    'sheet.setPrintSettings': direct(applyXlsxWorksheetPrintSettingsEdit),
    'sheet.setProtection': direct(applyXlsxSetWorksheetProtectionEdit),
    'sheet.setProtectedRanges': direct(applyXlsxSetProtectedRangesEdit),
    'sheet.setScenarios': direct(applyXlsxSetScenariosEdit),
    'sheet.setCellWatches': direct(applyXlsxSetCellWatchesEdit),
    'sheet.setIgnoredErrors': direct(applyXlsxSetIgnoredErrorsEdit),
    'sheet.setAutoFilter': direct(applyXlsxSetAutoFilterEdit),
    'sheet.setSortState': direct(applyXlsxSetSortStateEdit),
    'sheet.setCustomViews': direct(applyXlsxSetCustomSheetViewsEdit),
    'sheet.setCustomProperties': direct(applyXlsxSetWorksheetCustomPropertiesEdit),
    'workbook.setSmartTagRegistry': direct(applyXlsxSetSmartTagRegistryEdit),
    'sheet.setSmartTags': direct(applyXlsxSetWorksheetSmartTagsEdit),
    'sheet.setWebPublishItems': direct(applyXlsxSetWebPublishItemsEdit),
    'sheet.setViewState': direct(applyXlsxWorksheetViewStateEdit),
    'sheet.setFormatProperties': direct(applyXlsxWorksheetFormatPropertiesEdit),
    'sheet.setColumnProperties': direct(applyXlsxWorksheetColumnPropertiesEdit),
    'sheet.setTabColor': direct(applyXlsxWorksheetTabColorEdit),
    'sheet.setOutline': direct(applyXlsxWorksheetOutline),
    'sheet.setRowProperties': direct(applyXlsxWorksheetRowPropertiesEdit),
    'sheet.setCellProperties': direct(applyXlsxWorksheetCellPropertiesEdit),
    'sheet.unmergeCells': direct(applyXlsxUnmergeCellsEdit),
    'sheet.setHyperlink': direct(applyXlsxSetHyperlinkEdit),
    'sheet.deleteHyperlink': direct(applyXlsxDeleteHyperlinkEdit),
    'sheet.setComment': direct(applyXlsxSetCommentEdit),
    'sheet.setCommentLayout': direct(applyXlsxSetCommentLayoutEdit),
    'sheet.deleteComment': direct(applyXlsxDeleteCommentEdit),
    'sheet.setDataValidation': direct(applyXlsxSetDataValidationEdit),
    'sheet.deleteDataValidation': direct(applyXlsxDeleteDataValidationEdit),
    'sheet.setConditionalFormattingRule': direct(applyXlsxSetConditionalFormattingRuleEdit),
    'sheet.deleteConditionalFormattingRule': direct(applyXlsxDeleteConditionalFormattingRuleEdit),
    'sheet.setSparklineGroup': direct(applyXlsxSetSparklineGroupEdit),
    'sheet.insertSparkline': direct(applyXlsxInsertSparklineEdit),
    'sheet.setSparklineType': direct(applyXlsxSetSparklineTypeEdit),
    'sheet.deleteSparklineGroup': direct(applyXlsxDeleteSparklineGroupEdit),
    'sheet.setTypedCell': direct(applyXlsxWorksheetTypedCellEdit),
    'sheet.setSharedString': direct(applyXlsxSharedStringCellEdit),
    'sheet.setRichValue': direct(applyXlsxWorksheetRichValueEdit),
    'sheet.copyCell': direct(applyXlsxCopyCellEdit),
    'sheet.moveCell': (entries,command) => applyXlsxRangeMove(entries,{...command}),
    'sheet.moveRange': (entries,command) => applyXlsxRangeMove(entries,{...command}),
    'sheet.copyRange': direct(applyXlsxRangeCopy),
    'sheet.insertCells': direct(applyXlsxCellAxisEdit),
    'sheet.deleteCells': direct(applyXlsxCellAxisEdit),
    'sheet.mergeCells': direct(applyXlsxMergeCellsEdit),
    'sheet.insertRows': (entries, command) => applyXlsxGridAxisMutationEdit(entries, {
            sheetId:command.sheetId, axis:'row', mutation:'insert', start:command.beforeRow, count:command.count,
        }),
    'sheet.deleteRows': (entries, command) => applyXlsxGridAxisMutationEdit(entries, {
            sheetId:command.sheetId, axis:'row', mutation:'delete', start:command.startRow, count:command.count,
        }),
    'sheet.insertColumns': (entries, command) => applyXlsxGridAxisMutationEdit(entries, {
            sheetId:command.sheetId, axis:'column', mutation:'insert', start:command.beforeColumn, count:command.count,
        }),
    'sheet.deleteColumns': (entries, command) => applyXlsxGridAxisMutationEdit(entries, {
            sheetId:command.sheetId, axis:'column', mutation:'delete', start:command.startColumn, count:command.count,
        }),
    'sheet.moveRows': (entries, command) => applyXlsxGridAxisMutationEdit(entries, {
            sheetId:command.sheetId, axis:'row', mutation:'move', start:command.startRow, count:command.count, before:command.before, ...optionalField('overwrite', command.overwrite),
        }),
    'sheet.moveColumns': (entries, command) => applyXlsxGridAxisMutationEdit(entries, {
            sheetId:command.sheetId, axis:'column', mutation:'move', start:command.startColumn, count:command.count, before:command.before, ...optionalField('overwrite', command.overwrite),
        }),
    'workbook.compactSharedStrings': (entries) => compactXlsxSharedStrings(entries, { createMissing:true }),
    'sheet.setCell': (entries, command) => applyXlsxWorksheetEdit(entries, {
        kind: 'setCell', sheet: command.sheet, cell: command.cell, value: command.value,
        ...(command.formula !== undefined ? { formula: command.formula } : {}),
    }),
    'sheet.setRange': (entries, command) => {
        if (command.delimitedTarget!==undefined) {
            const {sheet:sheetId,startCell,values}=command;
            const ast=dataToolAst(entries,{sheetId,range:startCell});
            checkDelimitedTarget(delimitedTarget(ast,{sheetId,startCell,rowCount:values.length,columnCount:values[0]?.length??0}),
                command.delimitedTarget,'import');
        }
        return applyXlsxWorksheetEdit(entries,{kind:'setRange',sheet:command.sheet,startCell:command.startCell,values:command.values});
    },
    'sheet.sortRange': direct(applyXlsxSortRangeEdit),
    'sheet.filterRange': direct(applyXlsxFilterRangeEdit),
    'sheet.removeDuplicates': direct(applyXlsxRemoveDuplicatesEdit),
    'sheet.textToColumns': direct(applyXlsxTextToColumnsEdit),
    'sheet.addTable': direct(applyXlsxAddTableEdit),
    'sheet.updateTable': direct(applyXlsxUpdateTableEdit),
    'sheet.deleteTable': direct(applyXlsxDeleteTableEdit),
    'sheet.insertCellImage': direct(applyXlsxInsertCellImageEdit),
    'sheet.addImage': direct(applyXlsxAddImageEdit),
    'sheet.addFileAttachment': direct(applyXlsxAddAttachmentEdit),
    'sheet.addCamera': direct(applyXlsxAddCameraEdit),
    'sheet.addFormControl': direct(applyXlsxAddCheckboxEdit),
    'sheet.setCellCheckbox': direct(setXlsxCellCheckbox),
    'sheet.addFormCheckbox': direct(applyXlsxAddCheckboxEdit),
    'sheet.deleteFormControl': applyFormEdit,
    'sheet.setFormControlProperties': applyFormEdit,
    'sheet.setFormControlValue': applyFormEdit,
    'sheet.setFormControlLink': applyFormEdit,
    'sheet.setFormCheckboxState': applyFormEdit,
    'sheet.addShape': direct(applyXlsxInsertDrawingShapeEdit),
    'sheet.addTextBox': direct(applyXlsxInsertDrawingShapeEdit),
    'sheet.addWordArt': direct(applyXlsxInsertDrawingShapeEdit),
    'sheet.replaceDrawingImage': direct(applyXlsxReplaceDrawingImageEdit),
    'sheet.setShapeText': direct(applyXlsxSetShapeTextEdit),
    'sheet.setDrawingAlternativeText': direct(applyXlsxSetDrawingAlternativeTextEdit),
    'sheet.addChart': direct(applyXlsxAddChartEdit),
    'sheet.moveChartToSheet': direct(applyXlsxMoveChartToSheetEdit),
    'sheet.copyChart': direct(applyXlsxCopyChartEdit),
    'sheet.createPivotChart': (entries, command, options) => applyXlsxCreatePivotChartEdit(entries, command, options.workbookName ?? ''),
    'sheet.updateChartSeries': direct(applyXlsxUpdateChartSeriesEdit),
    'sheet.refreshChartCaches': direct(applyXlsxRefreshChartCachesEdit),
    'sheet.refreshWorksheetCharts': direct(applyXlsxRefreshWorksheetChartsEdit),
    'sheet.setChartType': direct(applyXlsxSetChartTypeEdit),
    'sheet.setChartCategoryAxis': direct(applyXlsxSetChartCategoryAxisEdit),
    'sheet.setChartTrendline': direct(applyXlsxSetChartTrendlineEdit),
    'sheet.setChartSecondaryAxis': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartAxisScale': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartLegend': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartTitle': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartDisplay': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartSource': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartElements': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartAppearance': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartSelection': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartDataLabels': direct(applyXlsxChartPresentationEdit),
    'sheet.setChartErrorBars': direct(applyXlsxChartPresentationEdit),
    'sheet.setDrawingAnchor': direct(applyXlsxSetDrawingAnchorEdit),
    'sheet.groupDrawings': direct(applyXlsxGroupDrawings),
    'sheet.setDrawingAppearance': direct(applyXlsxDrawingAppearance),
    'sheet.setDrawingRotation': direct(applyXlsxSetDrawingRotationEdit),
    'sheet.setDrawingCrop': direct(applyXlsxSetDrawingCropEdit),
    'sheet.deleteDrawing': direct(applyXlsxDeleteDrawingEdit),
    'sheet.addThreadedComment': direct(applyXlsxAddThreadedCommentEdit),
    'sheet.deleteThreadedComment': direct(applyXlsxDeleteThreadedCommentEdit),
    'sheet.setThreadedCommentText': direct(applyXlsxSetThreadedCommentTextEdit),
    'sheet.setThreadedCommentDone': direct(applyXlsxSetThreadedCommentDoneEdit),
};

const invalidating = new Set<SourceKind>([
    'workbook.upsertDefinedName',
    'workbook.deleteDefinedName',
    'workbook.importDelimitedSheet',
    'workbook.renameSheet',
    'workbook.copySheet',
    'workbook.deleteSheet',
    'workbook.importWorksheet',
    'sheet.setTypedCell',
    'sheet.setSharedString',
    'sheet.setRichValue',
    'sheet.copyCell',
    'sheet.moveCell',
    'sheet.moveRange',
    'sheet.copyRange',
    'sheet.insertCells',
    'sheet.deleteCells',
    'sheet.mergeCells',
    'sheet.insertRows',
    'sheet.deleteRows',
    'sheet.insertColumns',
    'sheet.deleteColumns',
    'sheet.moveRows',
    'sheet.moveColumns',
    'sheet.setCell',
    'sheet.setRange',
    'sheet.sortRange',
    'sheet.removeDuplicates',
    'sheet.textToColumns',
    'sheet.addTable',
    'sheet.updateTable',
    'sheet.deleteTable',
    'sheet.insertCellImage',
    'sheet.setCellCheckbox',
    'sheet.deleteFormControl',
    'sheet.setFormControlProperties',
    'sheet.setFormControlValue',
    'sheet.setFormControlLink',
    'sheet.setFormCheckboxState',
]);
export function isSourceKind(kind:string):kind is SourceKind {
    return Object.hasOwn(handlers,kind);
}
export const XLSX_COMMAND_CATALOG = Object.freeze(Object.keys(handlers).filter(isSourceKind).map(kind=>Object.freeze({
    kind,
    scope: kind.startsWith('workbook.') ? 'workbook' as const : 'worksheet' as const,
    transactional: true,
    invalidatesCalculation: invalidating.has(kind),
})));

export function applyXlsxCommand<K extends SourceKind>(entries:EntryMap, command:SourceCommand<K>, options:SourceOptions = {}) {
    const kind:K=command.kind;
    if (!isSourceKind(kind)) throw new Error('XLSX does not support edit command '+kind);
    const changed=handlers[kind](entries,command,options);
    if (invalidating.has(kind) && changed?.length) invalidateXlsxCalculationChain(entries);
}
