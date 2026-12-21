// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/commandProtocol.mjs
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

const handlers = new Map();
const descriptors = [];

function register(kind, handler, options = {}) {
    if (handlers.has(kind))
        throw new Error(`Duplicate XLSX command registration: ${kind}`);
    const descriptor = Object.freeze({
        kind,
        scope: kind.startsWith('workbook.') ? 'workbook' : 'worksheet',
        transactional: true,
        invalidatesCalculation: options.invalidatesCalculation === true,
    });
    handlers.set(kind, options.invalidatesCalculation ? withCalculationInvalidation(handler) : handler);
    descriptors.push(descriptor);
}

function withCalculationInvalidation(handler) {
    return (entries, command, options) => {
        const changed = handler(entries, command, options);
        if (changed?.length > 0)
            invalidateXlsxCalculationChain(entries);
    };
}

function direct(handler) {
    return (entries, command) => handler(entries, command);
}

register('workbook.setConnection', (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'setConnection' }));
register('workbook.removeConnection', (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'removeConnection', connectionId: command.connectionId }));
register('workbook.setPivotCache', (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'setPivotCache' }));
register('workbook.removePivotCache', (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'removePivotCache', cacheId: command.cacheId }));
register('workbook.removeExternalReference', (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'removeExternalReference', externalReferenceId: command.externalReferenceId, keepValues: command.keepValues, part: command.part }));
register('workbook.setWebPublishing', (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'setWebPublishing' }));
register('workbook.upsertCustomView', (entries, { kind: _kind, ...edit }) => applyXlsxWorkbookResourceEdit(entries, { ...edit, kind: 'upsertCustomView' }));
register('workbook.deleteCustomView', (entries, command) => applyXlsxWorkbookResourceEdit(entries, { kind: 'deleteCustomView', guid: command.guid }));
register('workbook.setSecurity', direct(applyXlsxWorkbookSecurityEdit));
register('workbook.rebuildCalculationChain', (entries) => rebuildXlsxCalculationChain(entries));
register('workbook.deleteCalculationChain', (entries) => deleteXlsxCalculationChain(entries));
register('workbook.recalculate', (entries, _command, options) => recalculateXlsxWorkbook(entries, options));
register('workbook.disableExternalRefresh', (entries) => disableXlsxExternalRefresh(entries));
register('sheet.setRangeStyle', direct(applyXlsxRangeStyleEdit));
register('sheet.autoFitColumns', (entries, command, options) => applyXlsxAutoFitColumnsEdit(entries, command, options));
register('sheet.autoFitRows', (entries, command, options) => applyXlsxAutoFitRowsEdit(entries, command, options));
register('workbook.setCalculation', direct(applyXlsxCalculationPropertiesEdit));
register('workbook.upsertDefinedName', (entries, command) => applyXlsxDefinedNameEdit(entries, {
    kind: 'upsertDefinedName', name: command.name, formula: command.formula, comment: command.comment,
    ...(command.scopeSheetId !== undefined ? { scopeSheetId: command.scopeSheetId } : {}),
    ...(command.hidden !== undefined ? { hidden: command.hidden } : {}),
}), { invalidatesCalculation: true });
register('workbook.deleteDefinedName', (entries, command) => applyXlsxDefinedNameEdit(entries, {
    kind: 'deleteDefinedName', name: command.name,
    ...(command.scopeSheetId !== undefined ? { scopeSheetId: command.scopeSheetId } : {}),
}), { invalidatesCalculation: true });
register('workbook.addSheet', (entries, command) => applyXlsxWorkbookStructureEdit(entries, {
    kind: 'addSheet', name: command.name, ...(command.position !== undefined ? { position: command.position } : {}),
}));
register('workbook.createChartDashboard', direct(applyXlsxChartDashboardEdit));
register('workbook.importDelimitedSheet', (entries, command) => {
    const { values } = command;
    const width = Array.isArray(values) && Array.isArray(values[0]) ? values[0].length : 0;
    if (!width || width > 16_384 || values.length * width > 50_000
        || values.some(row => !Array.isArray(row) || row.length !== width
            || row.some(value => value !== null && !['boolean', 'number', 'string'].includes(typeof value)))) {
        throw new Error('XLSX delimited input must be a rectangular typed grid of 1 to 50,000 cells');
    }
    const format = command.dateFormat;
    if (format !== undefined) {
        if (!format || !Array.isArray(format.ranges) || !format.ranges.length || format.ranges.length > width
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
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(sheet => sheet.name === command.name);
    const changed=[...structure,...cells];
    if (format) {
        const [range, ...additionalRanges] = format.ranges;
        changed.push(...applyXlsxRangeStyleEdit(entries,{ sheetId:sheet.id,range,additionalRanges,style:{numberFormat:format.numberFormat} }));
    }
    if (localQuery!==undefined) {
        if (values[0].some(v=>typeof v!=='string'||!v.trim())) throw new Error('查询表需要有效的文本列名。');
        const range='A1:'+formatXlsxCellReference({row:values.length,column:width});
        // Resize only a newly created data sheet. Keep user-configured
        // dimensions when placing an imported table on an existing worksheet.
        changed.push(...applyXlsxWorksheetFormatPropertiesEdit(entries,{sheetId:sheet.id,
            defaultColumnWidth:11.0769230769231,defaultRowHeight:16.8}));
        const edits=queryColumnWidths(values).map((columnWidth,i)=>({sheetId:sheet.id,min:i+1,max:i+1,width:columnWidth}));
        changed.push(...applyXlsxWorksheetColumnPropertiesEdits(entries,edits));
        changed.push(...applyXlsxAddTableEdit(entries,{sheetId:sheet.id,range,columns:values[0],localQuery}));
    }
    return [...new Set(changed)];
}, { invalidatesCalculation: true });
register('workbook.renameSheet', (entries, command, options) => applyXlsxWorkbookStructureEdit(entries, {
    kind: 'renameSheet', sheetId: command.sheetId, name: command.name, workbookName: options.workbookName,
}), { invalidatesCalculation: true });
register('workbook.copySheet', (entries, command) => applyXlsxWorkbookStructureEdit(entries, {
    kind: 'copySheet', sheetId: command.sheetId, name: command.name,
    ...(command.position !== undefined ? { position: command.position } : {}),
}), { invalidatesCalculation: true });
register('workbook.moveSheet', (entries, command) => applyXlsxWorkbookStructureEdit(entries, { kind: 'moveSheet', sheetId: command.sheetId, position: command.position }));
register('workbook.setSheetState', (entries, command) => applyXlsxWorkbookStructureEdit(entries, { kind: 'setSheetState', sheetId: command.sheetId, state: command.state }));
register('workbook.deleteSheet', (entries, command) => applyXlsxWorkbookStructureEdit(entries, { kind: 'deleteSheet', sheetId: command.sheetId }), { invalidatesCalculation: true });
register('workbook.setProperties', (entries, command) => {
    const changed = applyXlsxWorkbookPropertiesEdit(entries, command);
    if (changed.length > 0 && command.dateSystem !== undefined)
        invalidateXlsxCalculationChain(entries);
});
register('workbook.setView', direct(applyXlsxWorkbookViewEdit));
register('workbook.importWorksheet', direct(importXlsxWorksheetCopy), { invalidatesCalculation: true });

for (const [kind, handler] of [
    ['sheet.setProperties', applyXlsxWorksheetPropertiesEdit],
    ['sheet.setBackgroundImage', applyXlsxWorksheetBackground],
    ['sheet.setPhoneticProperties', applyXlsxWorksheetPhoneticPropertiesEdit],
    ['sheet.setPrintSettings', applyXlsxWorksheetPrintSettingsEdit],
    ['sheet.setProtection', applyXlsxSetWorksheetProtectionEdit],
    ['sheet.setProtectedRanges', applyXlsxSetProtectedRangesEdit],
    ['sheet.setScenarios', applyXlsxSetScenariosEdit],
    ['sheet.setCellWatches', applyXlsxSetCellWatchesEdit],
    ['sheet.setIgnoredErrors', applyXlsxSetIgnoredErrorsEdit],
    ['sheet.setAutoFilter', applyXlsxSetAutoFilterEdit],
    ['sheet.setSortState', applyXlsxSetSortStateEdit],
    ['sheet.setCustomViews', applyXlsxSetCustomSheetViewsEdit],
    ['sheet.setCustomProperties', applyXlsxSetWorksheetCustomPropertiesEdit],
    ['workbook.setSmartTagRegistry', applyXlsxSetSmartTagRegistryEdit],
    ['sheet.setSmartTags', applyXlsxSetWorksheetSmartTagsEdit],
    ['sheet.setWebPublishItems', applyXlsxSetWebPublishItemsEdit],
    ['sheet.setViewState', applyXlsxWorksheetViewStateEdit],
    ['sheet.setFormatProperties', applyXlsxWorksheetFormatPropertiesEdit],
    ['sheet.setColumnProperties', applyXlsxWorksheetColumnPropertiesEdit],
    ['sheet.setTabColor', applyXlsxWorksheetTabColorEdit],
    ['sheet.setOutline', applyXlsxWorksheetOutline],
    ['sheet.setRowProperties', applyXlsxWorksheetRowPropertiesEdit],
    ['sheet.setCellProperties', applyXlsxWorksheetCellPropertiesEdit],
    ['sheet.unmergeCells', applyXlsxUnmergeCellsEdit],
    ['sheet.setHyperlink', applyXlsxSetHyperlinkEdit],
    ['sheet.deleteHyperlink', applyXlsxDeleteHyperlinkEdit],
    ['sheet.setComment', applyXlsxSetCommentEdit],
    ['sheet.setCommentLayout', applyXlsxSetCommentLayoutEdit],
    ['sheet.deleteComment', applyXlsxDeleteCommentEdit],
    ['sheet.setDataValidation', applyXlsxSetDataValidationEdit],
    ['sheet.deleteDataValidation', applyXlsxDeleteDataValidationEdit],
    ['sheet.setConditionalFormattingRule', applyXlsxSetConditionalFormattingRuleEdit],
    ['sheet.deleteConditionalFormattingRule', applyXlsxDeleteConditionalFormattingRuleEdit],
    ['sheet.setSparklineGroup', applyXlsxSetSparklineGroupEdit],
    ['sheet.insertSparkline', applyXlsxInsertSparklineEdit],
    ['sheet.setSparklineType', applyXlsxSetSparklineTypeEdit],
    ['sheet.deleteSparklineGroup', applyXlsxDeleteSparklineGroupEdit],
]) register(kind, direct(handler));

for (const [kind, handler] of [
    ['sheet.setTypedCell', applyXlsxWorksheetTypedCellEdit],
    ['sheet.setSharedString', applyXlsxSharedStringCellEdit],
    ['sheet.setRichValue', applyXlsxWorksheetRichValueEdit],
    ['sheet.copyCell', applyXlsxCopyCellEdit],
    // The low-level transfer copies a payload only. Even a single cut must
    // retarget dependent formulas, rules and defined names in other parts.
    ['sheet.moveCell', applyXlsxRangeMove],
    ['sheet.moveRange', applyXlsxRangeMove],
    ['sheet.copyRange', applyXlsxRangeCopy],
    ['sheet.insertCells', applyXlsxCellAxisEdit],
    ['sheet.deleteCells', applyXlsxCellAxisEdit],
    ['sheet.mergeCells', applyXlsxMergeCellsEdit],
]) register(kind, direct(handler), { invalidatesCalculation: true });

for (const [kind, axis, mutation, startField] of [
    ['sheet.insertRows', 'row', 'insert', 'beforeRow'],
    ['sheet.deleteRows', 'row', 'delete', 'startRow'],
    ['sheet.insertColumns', 'column', 'insert', 'beforeColumn'],
    ['sheet.deleteColumns', 'column', 'delete', 'startColumn'],
    ['sheet.moveRows', 'row', 'move', 'startRow'],
    ['sheet.moveColumns', 'column', 'move', 'startColumn'],
]) register(kind, (entries, command) => applyXlsxGridAxisMutationEdit(entries, {
    sheetId: command.sheetId, axis, mutation, start: command[startField], count: command.count,
    ...(mutation === 'move' ? { before:command.before,overwrite:command.overwrite } : {}),
}), { invalidatesCalculation: true });

register('workbook.compactSharedStrings', (entries) => compactXlsxSharedStrings(entries, { createMissing:true }));
register('sheet.setCell', (entries, command) => applyXlsxWorksheetEdit(entries, {
    kind: 'setCell', sheet: command.sheet, cell: command.cell, value: command.value,
    ...(command.formula !== undefined ? { formula: command.formula } : {}),
}), { invalidatesCalculation: true });
register('sheet.setRange', (entries, command) => {
    if (command.delimitedTarget!==undefined) {
        const {sheet:sheetId,startCell,values}=command;
        const ast=dataToolAst(entries,{sheetId,range:startCell});
        checkDelimitedTarget(delimitedTarget(ast,{sheetId,startCell,rowCount:values.length,columnCount:values[0].length}),
            command.delimitedTarget,'import');
    }
    return applyXlsxWorksheetEdit(entries,{kind:'setRange',sheet:command.sheet,startCell:command.startCell,values:command.values});
}, { invalidatesCalculation: true });
register('sheet.sortRange', direct(applyXlsxSortRangeEdit), { invalidatesCalculation: true });
register('sheet.filterRange', direct(applyXlsxFilterRangeEdit));
register('sheet.removeDuplicates', direct(applyXlsxRemoveDuplicatesEdit), { invalidatesCalculation: true });
register('sheet.textToColumns', direct(applyXlsxTextToColumnsEdit), { invalidatesCalculation: true });
register('sheet.addTable', direct(applyXlsxAddTableEdit), { invalidatesCalculation: true });
register('sheet.updateTable', direct(applyXlsxUpdateTableEdit), { invalidatesCalculation: true });
register('sheet.deleteTable', direct(applyXlsxDeleteTableEdit), { invalidatesCalculation: true });
register('sheet.insertCellImage', direct(applyXlsxInsertCellImageEdit), { invalidatesCalculation: true });
register('sheet.addImage', direct(applyXlsxAddImageEdit));
register('sheet.addFileAttachment', direct(applyXlsxAddAttachmentEdit));
register('sheet.addCamera', direct(applyXlsxAddCameraEdit));
register('sheet.addFormControl',direct(applyXlsxAddCheckboxEdit));
register('sheet.setCellCheckbox',direct(setXlsxCellCheckbox),{invalidatesCalculation:true});
register('sheet.deleteFormControl',(entries,edit)=>deleteXlsxFormControl(entries,edit,applyXlsxDeleteDrawingEdit),{invalidatesCalculation:true});
register('sheet.setFormControlProperties',direct(editXlsxCheckbox),{invalidatesCalculation:true});
register('sheet.setFormControlValue',direct(editXlsxCheckbox),{invalidatesCalculation:true});
register('sheet.addFormCheckbox',direct(applyXlsxAddCheckboxEdit));
register('sheet.setFormControlLink',direct(editXlsxCheckbox),{invalidatesCalculation:true});
register('sheet.setFormCheckboxState',direct(editXlsxCheckbox),{invalidatesCalculation:true});
for (const kind of ['sheet.addShape','sheet.addTextBox','sheet.addWordArt']) register(kind,direct(applyXlsxInsertDrawingShapeEdit));
register('sheet.replaceDrawingImage', direct(applyXlsxReplaceDrawingImageEdit));
register('sheet.setShapeText',direct(applyXlsxSetShapeTextEdit));
register('sheet.setDrawingAlternativeText', direct(applyXlsxSetDrawingAlternativeTextEdit));
register('sheet.addChart', direct(applyXlsxAddChartEdit));
register('sheet.moveChartToSheet', direct(applyXlsxMoveChartToSheetEdit));
register('sheet.copyChart', direct(applyXlsxCopyChartEdit));
register('sheet.createPivotChart', (entries, command, options) => applyXlsxCreatePivotChartEdit(entries, command, options.workbookName));
register('sheet.updateChartSeries', direct(applyXlsxUpdateChartSeriesEdit));
register('sheet.refreshChartCaches', direct(applyXlsxRefreshChartCachesEdit));
register('sheet.refreshWorksheetCharts', direct(applyXlsxRefreshWorksheetChartsEdit));
register('sheet.setChartType', direct(applyXlsxSetChartTypeEdit));
register('sheet.setChartCategoryAxis', direct(applyXlsxSetChartCategoryAxisEdit));
register('sheet.setChartTrendline', direct(applyXlsxSetChartTrendlineEdit));
for (const kind of ['sheet.setChartSecondaryAxis', 'sheet.setChartAxisScale', 'sheet.setChartLegend', 'sheet.setChartTitle', 'sheet.setChartDisplay', 'sheet.setChartSource', 'sheet.setChartElements','sheet.setChartAppearance', 'sheet.setChartSelection',
    'sheet.setChartDataLabels', 'sheet.setChartErrorBars']) register(kind, direct(applyXlsxChartPresentationEdit));
register('sheet.setDrawingAnchor', direct(applyXlsxSetDrawingAnchorEdit));
register('sheet.groupDrawings', direct(applyXlsxGroupDrawings));
register('sheet.setDrawingAppearance', direct(applyXlsxDrawingAppearance));
register('sheet.setDrawingRotation', direct(applyXlsxSetDrawingRotationEdit));
register('sheet.setDrawingCrop', direct(applyXlsxSetDrawingCropEdit));
register('sheet.deleteDrawing', direct(applyXlsxDeleteDrawingEdit));
register('sheet.addThreadedComment', direct(applyXlsxAddThreadedCommentEdit));
register('sheet.deleteThreadedComment', direct(applyXlsxDeleteThreadedCommentEdit));
register('sheet.setThreadedCommentText', direct(applyXlsxSetThreadedCommentTextEdit));
register('sheet.setThreadedCommentDone', direct(applyXlsxSetThreadedCommentDoneEdit));

export const XLSX_COMMAND_CATALOG = Object.freeze(descriptors);

export function applyXlsxCommand(entries, command, options = {}) {
    const handler = handlers.get(command.kind);
    if (!handler)
        throw new Error(`XLSX does not support edit command ${command.kind}`);
    handler(entries, command, options);
}
