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
import { itemAt } from '@mokrew/contracts/field-values';
import type { XlsxGridAxisMutationEdit, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode, XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { controlChoice } from '../compatibility/controlHosts.js';
import { moveXlsxBoundObject, rebaseXlsxFormControls } from './worksheetFormControls.js';
import { shiftVolatileDependencies } from './volatileDependencies.js';
import { rewriteXlsxAxisPivots, translatedAxisRange } from './axisBindings.js';
import { isPassiveGridPart } from './gridSource.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { retainXlsxRuleIdentities, rebaseDeletedRuleOrigins } from './rangeMoveRules.js';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, visitOoxmlElements, } from '@mokrew/document/opc/ooxml/xmlAst';
import { MAX_XLSX_COLUMN, MAX_XLSX_ROW, formatXlsxCellReference, parseXlsxCellRangeReference, } from './cellReference.js';
import { parseXlsxFilterRange } from './filter.js';
import { rebaseReviewScopes } from './worksheetReviewExtensions.js';
import { rebaseSortAlternates } from './filterAlternates.js';
import { rebaseRichSort } from './richFilterSort.js';
import { viewCell, worksheetSelection } from './worksheetSelection.js';
import { compactXlsxCellMetadata } from './metadataEditor.js';
import { parseXlsxMetadataModel } from './metadata.js';
import { inspectXlsxPackage } from './package.js';
import { compactXlsxValueMetadata } from './richValueEditor.js';
import { compactXlsxSharedStrings } from './sharedStrings.js';
import { rewriteXlsxFormulaGridReferences } from './formulaReferences.js';
import { rewriteConsolidationSources } from './consolidation.js';
import { rewriteWorksheetColumns } from './worksheetDimensionEditor.js';
import { createXlsxReferenceTransform, transformXlsxGridItem } from './referenceTransform.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { applyXlsxDeleteHyperlinkEdit } from './hyperlinkEditor.js';
import { applyXlsxDeleteCommentEdit } from './commentEditor.js';
import { applyXlsxDeleteTableEdit } from './tableEditor.js';
import { applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
import { relatedFormulaOwners, detachedFormulaParts, rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { rewriteRuleExtensionScopes, worksheetRulePayloads } from './worksheetRuleExtensions.js';
import { cameraChoice } from './cameraDrawing.js';
import { cameraPair,moveCameraPair,syncCameraReferences } from './cameraLegacy.js';
import { findXlsxVmlNoteClients } from './comments.js';
import { XLSX_DATA_VALIDATION_X14_NAMESPACE, XLSX_DATA_VALIDATION_XM_NAMESPACE, } from './dataValidation.js';
import { selectedSheetData, resolveXlsxCells, resolveXlsxRows, ensureXlsxCell, ensureXlsxRow, updateXlsxWorksheetDimension, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
/**
 * Inserts or deletes complete worksheet rows/columns in the sparse XML grid.
 * Semantic reference owners are deliberately handled by the following address-
 * transform layer; this function owns physical row/c and column-format records.
 */
export function applyXlsxGridAxisMutationEdit(entries: Map<string, Uint8Array>, edit: XlsxGridAxisMutationEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    validateEdit(edit);
    if (edit.mutation === 'move' && edit.before !== undefined && (edit.overwrite ? edit.before === edit.start
        : edit.before >= edit.start && edit.before <= edit.start + edit.count)) return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet' || sheet.capabilities.content !== 'grid-read-write') {
        throw new Error(`XLSX ${sheet.kind} ${sheet.name} does not expose an editable cell grid`);
    }
    let model = parseXlsxWorksheetModel(entries, edit.sheetId);
    if (edit.mutation === 'move') assertReorderScope(model,edit);
    assertInsertionDoesNotOverflow(model, edit);
    const refs=referenceTransform(edit,sheet.name);
    rebaseXlsxFormControls(entries,workbook,(value,owner)=>refs.formula(value,{transformUnqualified:owner.id===sheet.id}),model);
    shiftVolatileDependencies(entries,workbook,sheet,edit as Parameters<typeof shiftVolatileDependencies>[3]);
    rewriteXlsxAxisPivots(entries,workbook.advancedData,model,edit as Parameters<typeof rewriteXlsxAxisPivots>[3],inspection.profile.spreadsheetml);
    removeSemanticsDeletedWithAxis(entries, edit, model);
    model = parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== inspection.profile.spreadsheetml
        || itemAt(roots, 0).name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const root = itemAt(roots, 0);
    retainXlsxRuleIdentities(root as Parameters<typeof retainXlsxRuleIdentities>[0], model);
    rebaseDeletedRuleOrigins(root as Parameters<typeof rebaseDeletedRuleOrigins>[0],edit as Parameters<typeof rebaseDeletedRuleOrigins>[1]);
    const sheetData = selectedSheetData(root, inspection.profile.spreadsheetml);
    if (!sheetData)
        throw new Error(`XLSX worksheet has no sheetData: ${sheet.partPath}`);
    relocateDeletedFormulaMasters(sheetData, inspection.profile.spreadsheetml, model, edit);
    if (edit.axis === 'row')
        mutateRows(sheetData, inspection.profile.spreadsheetml, edit);
    else {
        mutateCellsByColumn(sheetData, inspection.profile.spreadsheetml, edit);
        mutateColumnProperties(root, inspection.profile.spreadsheetml, edit);
    }
    rewriteWorksheetFormulaReferences(root, inspection.profile.spreadsheetml, sheet.name, edit);
    rewriteWorksheetRangeAnchors(root, inspection.profile.spreadsheetml, edit);
    updateXlsxWorksheetDimension(root, sheetData, inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, sheet.partPath, document);
    rewriteCommentParts(entries, model, edit);
    rewriteThreadedReview(entries,model,edit);
    rewriteDrawingAnchors(entries, model, edit);
    rewriteTableAxisParts(entries, model, inspection.profile.spreadsheetml, edit);
    rewriteCrossPartFormulaReferences(entries, workbook, sheet, inspection.profile.spreadsheetml, edit);
    // Moved formulas no longer occupy the addresses listed in the old calculation chain.
    if (workbook.calculationChain) invalidateXlsxCalculationChain(entries);
    if (edit.mutation !== 'insert') compactXlsxSharedStrings(entries);
    if (parseXlsxMetadataModel(entries)) {
        compactXlsxCellMetadata(entries);
        const metadata = parseXlsxMetadataModel(entries);
        if (metadata)
            compactXlsxValueMetadata(entries, metadata);
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function assertReorderScope(model: XlsxWorksheetModel,edit: XlsxGridAxisMutationEdit) {
    const { before } = edit;
    if (before === undefined) throw new RangeError('Missing XLSX axis destination');
    const first = Math.min(edit.start,before);
    const last = Math.max(edit.start + edit.count,before) - 1;
    const intersects = (range: string | ReturnType<typeof parseXlsxCellRangeReference>) => {
        const bounds = typeof range === 'string' ? parseXlsxCellRangeReference(range) : range;
        // Reordering shifts the intervening strip. An overwrite touches
        // only the source and the full destination, including its last row.
        if (edit.overwrite) return [edit.start,before].some(index=>
            bounds.start[edit.axis] < index + edit.count && bounds.end[edit.axis] >= index);
        return bounds.start[edit.axis] <= last && bounds.end[edit.axis] >= first;
    };
    if (edit.overwrite) {
        // Replacing cells cannot implicitly delete independently owned objects.
        const objects = [...model.comments, ...model.reviewConversations, ...model.hyperlinks];
        const scopes = [...model.dataValidations,...model.conditionalFormattingRules].flatMap(rule=>rule.ranges);
        for (const ref of [...objects.map(object=>object.reference), ...scopes]) {
            if (!ref || !translatedAxisRange(ref,edit as Parameters<typeof translatedAxisRange>[1])) throw Object.assign(new Error('覆盖目标包含批注、链接或规则。'),
                {code:'XLSX_BOUND_OBJECT',range:ref});
        }
    }
    const splitAxis = edit.axis === 'row' ? 'ySplit' : 'xSplit';
    if (model.views.some(view => view.pane?.state.startsWith('frozen') && Number(view.pane[splitAxis]) >= first))
        throw new Error('重排范围包含冻结行列。');
    if (model.autoFilter?.reference && intersects(model.autoFilter.reference) || model.tables.some(table => !translatedAxisRange(table.range,edit as Parameters<typeof translatedAxisRange>[1])))
        throw new Error('重排范围包含筛选区域或结构化表格。');
    if (model.mergedRanges.some(range => intersects(range.reference))
        || model.cells.some(cell => cell.formula && 'range' in cell.formula && cell.formula.range && intersects(cell.formula.range)))
        throw new Error('重排范围包含合并单元格或公式组。');
}

function rewriteThreadedReview(entries: Map<string, Uint8Array>, model: XlsxWorksheetModel, edit: XlsxGridAxisMutationEdit) {
    for (const part of new Set(model.threadedComments.map(comment => comment.partPath).filter(Boolean))) {
        const xml = readXlsxPartTree(entries,part);
        visitOoxmlElements(xml,node => {
            if (node.name.localName !== 'threadedComment') return;
            const reference = getOoxmlAttribute(node,undefined,'ref');
            if (reference) {
                const next = transformAnchorReference(reference,edit);
                if (!next) throw Object.assign(new Error('不能移除仍有关联讨论的单元格'),{code:'XLSX_BOUND_OBJECT',cell:reference,partPath:part});
                setOoxmlAttribute(node,ooxmlName('','ref',''),next.startCell);
            }
        });
        writeXlsxPartTree(entries,part,xml);
    }
}
function removeSemanticsDeletedWithAxis(entries: Map<string, Uint8Array>, edit: XlsxGridAxisMutationEdit, model: ReturnType<typeof parseXlsxWorksheetModel>): void {
    if (edit.mutation !== 'delete')
        return;
    for (const table of model.tables) {
        const range = parseXlsxCellRangeReference(table.range);
        if (!transformAnchorReference(table.range, edit)) {
            applyXlsxDeleteTableEdit(entries, { sheetId: edit.sheetId, tableId: table.id });
            continue;
        }
        if (edit.axis !== 'row') continue;
        const deletedEnd = edit.start + edit.count - 1;
        const header = table.headerRowCount && edit.start <= range.start.row && deletedEnd >= range.start.row;
        const totals = table.totalsRowCount && edit.start <= range.end.row && deletedEnd >= range.end.row;
        if (header || totals) throw new Error('请先在表格工具中调整标题行或汇总行。');
    }
    for (const hyperlink of model.hyperlinks) {
        if (transformAnchorReference(hyperlink.reference, edit) !== undefined)
            continue;
        applyXlsxDeleteHyperlinkEdit(entries, { sheetId: edit.sheetId, range: hyperlink.reference });
    }
    for (const comment of model.comments) {
        if (transformAnchorReference(comment.reference, edit) !== undefined)
            continue;
        applyXlsxDeleteCommentEdit(entries, { sheetId: edit.sheetId, cell: comment.reference });
    }
}
function relocateDeletedFormulaMasters(sheetData: OoxmlXmlElement, namespaceUri: string, model: ReturnType<typeof parseXlsxWorksheetModel>, edit: XlsxGridAxisMutationEdit): void {
    if (edit.mutation !== 'delete')
        return;
    const deletedEnd = edit.start + edit.count - 1;
    for (const cellModel of model.cells) {
        const formula = cellModel.formula;
        if (!formula || (formula.kind === 'shared' && formula.role !== 'master')
            || formula.kind === 'normal')
            continue;
        const coordinate = edit.axis === 'row' ? cellModel.row : cellModel.column;
        if (coordinate < edit.start || coordinate > deletedEnd)
            continue;
        const transformedRange = rewriteXlsxFormulaGridReferences(formula.range.reference, {
            axis: edit.axis, mutation: 'delete', start: edit.start, count: edit.count,
        });
        if (transformedRange === '#REF!')
            continue;
        const originalRange = formula.range;
        const survivor = edit.axis === 'row'
            ? { column: originalRange.start.column, row: deletedEnd + 1 }
            : { column: deletedEnd + 1, row: originalRange.start.row };
        if (survivor.column > originalRange.end.column || survivor.row > originalRange.end.row)
            continue;
        const sourceRow = resolveXlsxRows(sheetData, namespaceUri)
            .find(({ index }) => index === cellModel.row)?.element;
        const sourceCell = sourceRow && resolveXlsxCells(sourceRow, cellModel.row, namespaceUri)
            .find(({ reference }) => reference.column === cellModel.column)?.element;
        const sourceFormula = sourceCell && childOoxmlElements(sourceCell, namespaceUri, 'f')[0];
        if (!sourceCell || !sourceFormula) {
            throw new Error(`XLSX formula master XML is missing during axis deletion: ${cellModel.reference}`);
        }
        const destinationRow = ensureXlsxRow(sheetData, namespaceUri, survivor.row);
        const destinationCell = ensureXlsxCell(destinationRow, namespaceUri, survivor);
        const existingFormula = childOoxmlElements(destinationCell, namespaceUri, 'f')[0];
        const clone = cloneOoxmlNode(sourceFormula);
        if (existingFormula)
            destinationCell.children.splice(destinationCell.children.indexOf(existingFormula), 1, clone);
        else {
            const insertion = destinationCell.children.findIndex((node) => node.kind === 'element'
                && node.name.namespaceUri === namespaceUri
                && (node.name.localName === 'v' || node.name.localName === 'is' || node.name.localName === 'extLst'));
            destinationCell.children.splice(insertion < 0 ? destinationCell.children.length : insertion, 0, clone);
        }
        if (formula.kind === 'dynamicArray') {
            setOoxmlAttribute(destinationCell, ooxmlName('', 'cm', ''), getOoxmlAttribute(sourceCell, undefined, 'cm'));
        }
    }
}

function rewriteWorksheetFormulaReferences(root: OoxmlXmlElement, spreadsheetNamespace: string, sheetName: string, edit: XlsxGridAxisMutationEdit): void {
    const {mutation,range} = referenceTransform(edit);
    visitFormulaElements(root, (element) => {
        if (element.name.localName==='dataRefs') rewriteConsolidationSources(element as Parameters<typeof rewriteConsolidationSources>[0],sheetName,ref=>range(ref)?.reference);
        rewriteFormulaHost(element, text => rewriteXlsxFormulaGridReferences(text, mutation, {
            targetSheetName: sheetName, transformUnqualified: true,
        }));
        if (element.name.namespaceUri === spreadsheetNamespace && element.name.localName === 'f') {
            for (const name of ['ref', 'r1', 'r2']) {
                const value = getOoxmlAttribute(element, undefined, name);
                if (value === undefined)
                    continue;
                setOoxmlAttribute(element, ooxmlName('', name, ''), rewriteXlsxFormulaGridReferences(value, mutation, { targetSheetName: sheetName, transformUnqualified: true }));
            }
        }
    });
}
function rewriteWorksheetRangeAnchors(root: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    const mergeContainers = childOoxmlElements(root, spreadsheetNamespace, 'mergeCells');
    for (const container of mergeContainers) {
        for (const element of [...childOoxmlElements(container, spreadsheetNamespace, 'mergeCell')]) {
            const transformed = transformAnchorReference(requiredAttribute(element, 'ref', 'mergeCell'), edit);
            if (!transformed || transformed.startCell === transformed.endCell) {
                container.children.splice(container.children.indexOf(element), 1);
            }
            else
                setOoxmlAttribute(element, ooxmlName('', 'ref', ''), transformed.reference);
        }
        const remaining = childOoxmlElements(container, spreadsheetNamespace, 'mergeCell');
        if (remaining.length === 0)
            root.children.splice(root.children.indexOf(container), 1);
        else
            setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(remaining.length));
    }
    for (const container of childOoxmlElements(root, spreadsheetNamespace, 'hyperlinks')) {
        for (const element of [...childOoxmlElements(container, spreadsheetNamespace, 'hyperlink')]) {
            const transformed = transformAnchorReference(requiredAttribute(element, 'ref', 'hyperlink'), edit);
            if (!transformed)
                container.children.splice(container.children.indexOf(element), 1);
            else
                setOoxmlAttribute(element, ooxmlName('', 'ref', ''), transformed.reference);
        }
        if (childOoxmlElements(container, spreadsheetNamespace, 'hyperlink').length === 0) {
            root.children.splice(root.children.indexOf(container), 1);
        }
    }
    for (const container of [...childOoxmlElements(root, spreadsheetNamespace, 'conditionalFormatting')]) {
        const transformed = transformSequenceOfReferences(requiredAttribute(container, 'sqref', 'conditionalFormatting'), edit);
        if (transformed.length === 0)
            root.children.splice(root.children.indexOf(container), 1);
        else
            setOoxmlAttribute(container, ooxmlName('', 'sqref', ''), transformed.join(' '));
    }
    for (const container of [...childOoxmlElements(root, spreadsheetNamespace, 'dataValidations')]) {
        for (const rule of [...childOoxmlElements(container, spreadsheetNamespace, 'dataValidation')]) {
            const transformed = transformSequenceOfReferences(requiredAttribute(rule, 'sqref', 'dataValidation'), edit);
            if (transformed.length === 0)
                container.children.splice(container.children.indexOf(rule), 1);
            else
                setOoxmlAttribute(rule, ooxmlName('', 'sqref', ''), transformed.join(' '));
        }
        cleanupCountedContainer(root, container, spreadsheetNamespace, 'dataValidation');
    }
    rewriteRuleExtensionScopes(root as Parameters<typeof rewriteRuleExtensionScopes>[0],value=>transformSequenceOfReferences(value,edit));
    for (const container of worksheetRulePayloads(root as Parameters<typeof worksheetRulePayloads>[0],'dataValidations')) {
        for (const rule of [...childOoxmlElements(container, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'dataValidation')]) {
            const sqref = childOoxmlElements(rule, XLSX_DATA_VALIDATION_XM_NAMESPACE, 'sqref')[0];
            if (!sqref)
                continue;
            const transformed = transformSequenceOfReferences(elementText(sqref), edit);
            if (transformed.length === 0)
                container.children.splice(container.children.indexOf(rule), 1);
            else
                setElementText(sqref, transformed.join(' '));
        }
        cleanupCountedNestedContainer(root, container, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'dataValidation');
    }
    const sparklineGroups = worksheetRulePayloads(root as Parameters<typeof worksheetRulePayloads>[0],'sparklineGroups');
    for (const groups of [...sparklineGroups]) {
        for (const group of [...childOoxmlElements(groups, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'sparklineGroup')]) {
            const sparklines = childOoxmlElements(group, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'sparklines')[0];
            if (!sparklines)
                continue;
            for (const sparkline of [...childOoxmlElements(sparklines, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'sparkline')]) {
                const sqref = childOoxmlElements(sparkline, XLSX_DATA_VALIDATION_XM_NAMESPACE, 'sqref')[0];
                if (!sqref)
                    continue;
                const transformed = transformAnchorReference(elementText(sqref), edit);
                if (!transformed)
                    sparklines.children.splice(sparklines.children.indexOf(sparkline), 1);
                else
                    setElementText(sqref, transformed.startCell);
            }
            if (childOoxmlElements(sparklines, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'sparkline').length === 0) {
                groups.children.splice(groups.children.indexOf(group), 1);
            }
        }
        if (childOoxmlElements(groups, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'sparklineGroup').length === 0) {
            removeNestedElement(root, groups);
        }
    }
    rewriteWorksheetFilterAnchors(root, spreadsheetNamespace, edit);
    rewriteCustomSheetViewAnchors(root, spreadsheetNamespace, edit);
    rewriteWorksheetReviewAnchors(root, spreadsheetNamespace, edit);
    rewriteSmartTagAnchors(root, spreadsheetNamespace, edit);
    rewriteWebPublishAnchors(root, spreadsheetNamespace, edit);
    rewritePageBreaks(root, spreadsheetNamespace, edit);
    pruneEmptyExtensionContainers(root, spreadsheetNamespace);
}
function rewriteWebPublishAnchors(root: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    const container = childOoxmlElements(root, spreadsheetNamespace, 'webPublishItems')[0];
    if (!container)
        return;
    for (const item of [...childOoxmlElements(container, spreadsheetNamespace, 'webPublishItem')]) {
        const sourceRef = getOoxmlAttribute(item, undefined, 'sourceRef');
        if (sourceRef === undefined)
            continue;
        const transformed = transformAnchorReference(sourceRef, edit);
        if (!transformed)
            container.children.splice(container.children.indexOf(item), 1);
        else
            setOoxmlAttribute(item, ooxmlName('', 'sourceRef', ''), transformed.reference);
    }
    const remaining = childOoxmlElements(container, spreadsheetNamespace, 'webPublishItem');
    if (remaining.length === 0)
        root.children.splice(root.children.indexOf(container), 1);
    else
        setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(remaining.length));
}
function rewriteSmartTagAnchors(root: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    const container = childOoxmlElements(root, spreadsheetNamespace, 'smartTags')[0];
    if (!container)
        return;
    for (const collection of [...childOoxmlElements(container, spreadsheetNamespace, 'cellSmartTags')]) {
        const transformed = transformAnchorReference(requiredAttribute(collection, 'r', 'cellSmartTags'), edit);
        if (!transformed)
            container.children.splice(container.children.indexOf(collection), 1);
        else
            setOoxmlAttribute(collection, ooxmlName('', 'r', ''), transformed.startCell);
    }
    if (childOoxmlElements(container, spreadsheetNamespace, 'cellSmartTags').length === 0) {
        root.children.splice(root.children.indexOf(container), 1);
    }
}
function rewriteCustomSheetViewAnchors(root: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    const container = childOoxmlElements(root, spreadsheetNamespace, 'customSheetViews')[0];
    if (!container)
        return;
    for (const view of childOoxmlElements(container, spreadsheetNamespace, 'customSheetView')) {
        rewriteOptionalCellAttribute(view, 'topLeftCell', edit);
        const pane = childOoxmlElements(view, spreadsheetNamespace, 'pane')[0];
        if (pane)
            rewriteOptionalCellAttribute(pane, 'topLeftCell', edit);
        const selection = childOoxmlElements(view, spreadsheetNamespace, 'selection')[0];
        if (selection) {
            const rawRanges = getOoxmlAttribute(selection, undefined, 'sqref') ?? 'A1';
            const original = worksheetSelection({
                activeCell: getOoxmlAttribute(selection, undefined, 'activeCell'),
                activeCellId: Number(getOoxmlAttribute(selection, undefined, 'activeCellId') ?? '0'),
                ranges: rawRanges.trim().split(/\s+/u),
            }, true);
            let ranges = transformSequenceOfReferences(original.ranges.join(' '), edit);
            if (ranges.length === 0)
                ranges = ['A1'];
            setOoxmlAttribute(selection, ooxmlName('', 'sqref', ''), ranges.join(' '));
            const transformed = transformAnchorReference(original.activeCell, edit);
            const fallback = parseXlsxCellRangeReference(itemAt(ranges, Math.min(original.activeCellId, ranges.length - 1))).startCell;
            const next = worksheetSelection({ ranges, activeCell: transformed?.startCell ?? fallback });
            setOoxmlAttribute(selection, ooxmlName('', 'activeCellId', ''), String(next.activeCellId));
            setOoxmlAttribute(selection, ooxmlName('', 'activeCell', ''), next.activeCell);
        }
        rewritePageBreaks(view, spreadsheetNamespace, edit);
        rewriteWorksheetFilterAnchors(view, spreadsheetNamespace, edit);
    }
}
function rewriteOptionalCellAttribute(element: OoxmlXmlElement, attribute: string, edit: XlsxGridAxisMutationEdit): void {
    const value = getOoxmlAttribute(element, undefined, attribute);
    if (value === undefined)
        return;
    const transformed = transformAnchorReference(viewCell(value), edit);
    setOoxmlAttribute(element, ooxmlName('', attribute, ''), transformed?.startCell);
}
function rewriteWorksheetFilterAnchors(root: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    const autoFilter = childOoxmlElements(root, spreadsheetNamespace, 'autoFilter')[0];
    if (autoFilter) {
        const rawReference = getOoxmlAttribute(autoFilter, '', 'ref');
        let transformedFilter: XlsxCellRangeReference | undefined;
        let originalFilter: XlsxCellRangeReference | undefined;
        if (rawReference) {
            originalFilter = parseXlsxFilterRange(rawReference);
            transformedFilter = transformAnchorReference(originalFilter.reference, edit);
            if (!transformedFilter) {
                root.children.splice(root.children.indexOf(autoFilter), 1);
            }
            else if (transformedFilter.reference!==originalFilter.reference) {
                setOoxmlAttribute(autoFilter, ooxmlName('', 'ref', ''), transformedFilter.reference);
            }
        }
        if (root.children.includes(autoFilter)) {
            if (edit.axis === 'column' && originalFilter && transformedFilter) {
                for (const column of [...childOoxmlElements(autoFilter, spreadsheetNamespace, 'filterColumn')]) {
                    const rawColumnId = getOoxmlAttribute(column, '', 'colId');
                    if (!/^\d+$/u.test(rawColumnId??''))
                        throw new Error(`XLSX filterColumn colId is invalid: ${rawColumnId}`);
                    const sourceColumn = originalFilter.start.column + Number(rawColumnId);
                    const transformedColumn = transformAnchorReference(formatXlsxCellReference({
                        column: sourceColumn,
                        row: originalFilter.start.row,
                    }), edit);
                    if (!transformedColumn)
                        autoFilter.children.splice(autoFilter.children.indexOf(column), 1);
                    else
                        setOoxmlAttribute(column, ooxmlName('', 'colId', ''), String(transformedColumn.start.column - transformedFilter.start.column));
                }
            }
            const nestedSort = childOoxmlElements(autoFilter, spreadsheetNamespace, 'sortState')[0];
            if (nestedSort && !rewriteSortStateAnchors(nestedSort, spreadsheetNamespace, edit)) {
                autoFilter.children.splice(autoFilter.children.indexOf(nestedSort), 1);
            }
        }
    }
    const sortState = childOoxmlElements(root, spreadsheetNamespace, 'sortState')[0];
    if (sortState && !rewriteSortStateAnchors(sortState, spreadsheetNamespace, edit)) {
        root.children.splice(root.children.indexOf(sortState), 1);
    }
}
function rewriteSortStateAnchors(sortState: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): boolean {
    const original = parseXlsxFilterRange(getOoxmlAttribute(sortState, '', 'ref')).reference;
    const transformedState = transformAnchorReference(original, edit);
    if (!transformedState)
        return false;
    if (transformedState.reference!==original)
        setOoxmlAttribute(sortState, ooxmlName('', 'ref', ''), transformedState.reference);
    for (const condition of [...childOoxmlElements(sortState, spreadsheetNamespace, 'sortCondition')]) {
        const key = parseXlsxFilterRange(getOoxmlAttribute(condition, '', 'ref')).reference;
        const transformed = transformAnchorReference(key, edit);
        if (!transformed)
            sortState.children.splice(sortState.children.indexOf(condition), 1);
        else if (transformed.reference!==key)
            setOoxmlAttribute(condition, ooxmlName('', 'ref', ''), transformed.reference);
    }
    rebaseSortAlternates(sortState as Parameters<typeof rebaseSortAlternates>[0],spreadsheetNamespace,ref=>transformAnchorReference(ref,edit)?.reference);
    rebaseRichSort(sortState as Parameters<typeof rebaseRichSort>[0],spreadsheetNamespace,ref=>transformAnchorReference(ref,edit)?.reference);
    return true;
}
function rewriteWorksheetReviewAnchors(root: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    const scenarios = childOoxmlElements(root, spreadsheetNamespace, 'scenarios')[0];
    if (scenarios) {
        const rawSummaryRanges = getOoxmlAttribute(scenarios, undefined, 'sqref');
        if (rawSummaryRanges !== undefined) {
            const transformed = transformSequenceOfReferences(rawSummaryRanges, edit);
            setOoxmlAttribute(scenarios, ooxmlName('', 'sqref', ''), transformed.length ? transformed.join(' ') : undefined);
        }
        for (const scenario of childOoxmlElements(scenarios, spreadsheetNamespace, 'scenario')) {
            for (const input of childOoxmlElements(scenario, spreadsheetNamespace, 'inputCells')) {
                if (booleanXmlAttribute(input, 'undone') || booleanXmlAttribute(input, 'deleted'))
                    continue;
                const reference = requiredAttribute(input, 'r', 'scenario inputCells');
                const transformed = transformAnchorReference(reference, edit);
                if (transformed)
                    setOoxmlAttribute(input, ooxmlName('', 'r', ''), transformed.startCell);
                else
                    setOoxmlAttribute(input, ooxmlName('', 'deleted', ''), '1');
            }
        }
    }
    const cellWatches = childOoxmlElements(root, spreadsheetNamespace, 'cellWatches')[0];
    if (cellWatches) {
        for (const watch of [...childOoxmlElements(cellWatches, spreadsheetNamespace, 'cellWatch')]) {
            const transformed = transformAnchorReference(requiredAttribute(watch, 'r', 'cellWatch'), edit);
            if (!transformed)
                cellWatches.children.splice(cellWatches.children.indexOf(watch), 1);
            else
                setOoxmlAttribute(watch, ooxmlName('', 'r', ''), transformed.startCell);
        }
        if (childOoxmlElements(cellWatches, spreadsheetNamespace, 'cellWatch').length === 0) {
            root.children.splice(root.children.indexOf(cellWatches), 1);
        }
    }
    rebaseReviewScopes(root as Parameters<typeof rebaseReviewScopes>[0],refs=>transformSequenceOfReferences(refs.join(' '),edit));
}
function booleanXmlAttribute(element: OoxmlXmlElement, name: string): boolean {
    const value = getOoxmlAttribute(element, undefined, name);
    return value === '1' || value === 'true';
}
function rewritePageBreaks(root: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    for (const [kind, breakAxis] of [['rowBreaks', 'row'], ['colBreaks', 'column']]) {
        const container = childOoxmlElements(root, spreadsheetNamespace, kind)[0];
        if (!container)
            continue;
        const breaks = childOoxmlElements(container, spreadsheetNamespace, 'brk');
        for (const pageBreak of breaks) {
            if (edit.axis === breakAxis) {
                const position = Number(requiredAttribute(pageBreak, 'id', 'brk'));
                setOoxmlAttribute(pageBreak, ooxmlName('', 'id', ''), String(transformZeroBasedAnchor(position, edit)));
            }
            else {
                const min = Number(getOoxmlAttribute(pageBreak, undefined, 'min') ?? '0');
                const max = Number(getOoxmlAttribute(pageBreak, undefined, 'max') ?? '0');
                const extentMaximum = breakAxis === 'row' ? MAX_XLSX_COLUMN - 1 : MAX_XLSX_ROW - 1;
                const transformed = transformZeroBasedInterval(min, max, extentMaximum, edit);
                setOoxmlAttribute(pageBreak, ooxmlName('', 'min', ''), String(transformed.min));
                setOoxmlAttribute(pageBreak, ooxmlName('', 'max', ''), String(transformed.max));
            }
        }
        setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(breaks.length));
        setOoxmlAttribute(container, ooxmlName('', 'manualBreakCount', ''), String(breaks.filter((pageBreak) => {
            const raw = getOoxmlAttribute(pageBreak, undefined, 'man');
            return raw === '1' || raw === 'true';
        }).length));
    }
}
function transformZeroBasedInterval(min: number, max: number, maximum: number, edit: XlsxGridAxisMutationEdit): Readonly<{ min: number; max: number }> {
    return referenceTransform(edit).zeroBasedInterval(min, max, maximum);
}
function transformSequenceOfReferences(value: string, edit: XlsxGridAxisMutationEdit): readonly string[] {
    return referenceTransform(edit).sequence(value);
}
function transformAnchorReference(value: string, edit: XlsxGridAxisMutationEdit): XlsxCellRangeReference | undefined {
    return referenceTransform(edit).range(value);
}
function requiredAttribute(element: OoxmlXmlElement, name: string, label: string): string {
    const value = getOoxmlAttribute(element, undefined, name);
    if (!value)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function cleanupCountedContainer(root: OoxmlXmlElement, container: OoxmlXmlElement, namespaceUri: string, childName: string): void {
    const remaining = childOoxmlElements(container, namespaceUri, childName);
    if (remaining.length === 0)
        root.children.splice(root.children.indexOf(container), 1);
    else
        setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(remaining.length));
}
function cleanupCountedNestedContainer(root: OoxmlXmlElement, container: OoxmlXmlElement, namespaceUri: string, childName: string): void {
    const remaining = childOoxmlElements(container, namespaceUri, childName);
    if (remaining.length === 0)
        removeNestedElement(root, container);
    else
        setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(remaining.length));
}
function removeNestedElement(root: OoxmlXmlElement, target: OoxmlXmlElement): boolean {
    for (const child of childOoxmlElements(root)) {
        const index = child.children.indexOf(target);
        if (index >= 0) {
            child.children.splice(index, 1);
            return true;
        }
        if (removeNestedElement(child, target))
            return true;
    }
    return false;
}
function pruneEmptyExtensionContainers(root: OoxmlXmlElement, spreadsheetNamespace: string): void {
    for (const extensionList of [...findOoxmlElements(root, spreadsheetNamespace, 'extLst')]) {
        for (const extension of [...childOoxmlElements(extensionList, spreadsheetNamespace, 'ext')]) {
            if (childOoxmlElements(extension).length === 0)
                extensionList.children.splice(extensionList.children.indexOf(extension), 1);
        }
        if (childOoxmlElements(extensionList).length === 0)
            removeNestedElement(root, extensionList);
    }
}
function elementText(element: OoxmlXmlElement): string {
    let value = '';
    for (const node of element.children)
        if (node.kind === 'text' || node.kind === 'cdata')
            value += node.value;
    return value;
}
function setElementText(element: OoxmlXmlElement, value: string): void {
    element.children = element.children.filter((node) => node.kind !== 'text' && node.kind !== 'cdata');
    element.children.unshift({ kind: 'text', value });
}
function rewriteCommentParts(entries: Map<string, Uint8Array>, model: ReturnType<typeof parseXlsxWorksheetModel>, edit: XlsxGridAxisMutationEdit): void {
    if (model.comments.length === 0)
        return;
    if (model.commentsPartPath && entries.has(model.commentsPartPath)) {
        const document = readXlsxPartTree(entries, model.commentsPartPath);
        visitOoxmlElements(document, (element) => {
            if (element.name.localName !== 'comment')
                return;
            const reference = getOoxmlAttribute(element, undefined, 'ref');
            if (!reference)
                return;
            const transformed = transformAnchorReference(reference, edit);
            if (!transformed)
                throw new Error(`XLSX live comment was deleted without lifecycle cleanup: ${reference}`);
            setOoxmlAttribute(element, ooxmlName('', 'ref', ''), transformed.startCell);
        });
        writeXlsxPartTree(entries, model.commentsPartPath, document);
    }
    if (model.legacyDrawingPartPath && entries.has(model.legacyDrawingPartPath)) {
        const document = readXlsxPartTree(entries, model.legacyDrawingPartPath);
        for (const client of findXlsxVmlNoteClients(document)) {
            const row = Number(vmlChildText(client, 'Row'));
            const column = Number(vmlChildText(client, 'Column'));
            if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column)) {
                throw new Error('XLSX VML Note Row/Column is invalid during axis transformation');
            }
            const transformed = transformAnchorReference(formatXlsxCellReference({
                column: column + 1,
                row: row + 1,
            }), edit);
            if (!transformed)
                throw new Error('XLSX live VML Note was deleted without lifecycle cleanup');
            setVmlChildText(client, 'Row', String(transformed.start.row - 1));
            setVmlChildText(client, 'Column', String(transformed.start.column - 1));
            const anchor = childOoxmlElements(client, client.name.namespaceUri, 'Anchor')[0];
            if (anchor) {
                const values = elementText(anchor).split(',').map((value) => Number(value.trim()));
                if (values.length !== 8 || values.some((value) => !Number.isSafeInteger(value))) {
                    throw new Error('XLSX VML Note Anchor is invalid during axis transformation');
                }
                const coordinateIndexes = edit.axis === 'column' ? [0, 4] : [2, 6];
                for (const index of coordinateIndexes)
                    values[index] = transformZeroBasedAnchor(itemAt(values, index), edit);
                setElementText(anchor, values.join(', '));
            }
        }
        writeXlsxPartTree(entries, model.legacyDrawingPartPath, document);
    }
}
function transformZeroBasedAnchor(value: number, edit: XlsxGridAxisMutationEdit): number {
    return referenceTransform(edit).zeroBasedCoordinate(value);
}
function referenceTransform(edit: XlsxGridAxisMutationEdit,targetSheetName?: string) {
    return createXlsxReferenceTransform({
        axis: edit.axis,
        mutation: edit.mutation,
        start: edit.start,
        count: edit.count,
        ...(edit.mutation === 'move' ? { before:edit.before,overwrite:edit.overwrite } : {}),
    },{targetSheetName});
}
function vmlChildText(parent: OoxmlXmlElement, localName: string): string | undefined {
    const child = childOoxmlElements(parent, parent.name.namespaceUri, localName)[0];
    return child ? elementText(child).trim() : undefined;
}
function setVmlChildText(parent: OoxmlXmlElement, localName: string, value: string): void {
    const child = childOoxmlElements(parent, parent.name.namespaceUri, localName)[0];
    if (!child)
        throw new Error(`XLSX VML Note ${localName} is missing during axis transformation`);
    setElementText(child, value);
}
export function rewriteDrawingAnchors(entries: Map<string, Uint8Array>, model: XlsxWorksheetModel, edit: XlsxGridAxisMutationEdit) {
    const coordinate = edit.axis === 'row' ? 'row' : 'col';
    const maximum = edit.axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
    for (const part of new Set(model.drawings.map(item => item.drawingPartPath))) {
        const xml = readXlsxPartTree(entries, part);
        const root = xml.children.find(node => node.kind === 'element');
        if (!root) throw new Error('Missing XLSX drawing root');
        const namespace = root.name.namespaceUri;
        const controls=new Map(model.drawings.filter(d=>d.control && d.drawingPartPath===part)
            .map(d=>[String(d.numericId),d]));
        let updatedModel: XlsxWorksheetModel;
        for (const owner of childOoxmlElements(root)) {
            const form=controlChoice(root,owner,controls);
            const choice=form ? undefined : cameraChoice(root,owner);
            const anchor=form ?? choice?.anchor ?? owner;
            if(anchor.name.namespaceUri!==namespace)continue;
            const kind = anchor.name.localName;
            const behavior = getOoxmlAttribute(anchor, undefined, 'editAs');
            if (!['oneCellAnchor', 'twoCellAnchor'].includes(kind) || behavior === 'absolute') continue;
            const anchorCoordinate = (local:string,axis:string) => {
                const point = firstOoxmlElement(anchor,namespace,local);
                const value = point && firstOoxmlElement(point,namespace,axis);
                if (!value) throw new Error('Missing XLSX drawing anchor '+local+' '+axis);
                return value;
            };
            const from = anchorCoordinate('from',coordinate);
            const to = kind === 'twoCellAnchor'
                ? anchorCoordinate('to',coordinate) : undefined;
            const first = Number(elementText(from));
            const updated = transformZeroBasedAnchor(first, edit);
            if (edit.overwrite && transformXlsxGridItem(first+1,edit)===undefined)
                throw Object.assign(new Error('覆盖目标包含绘图锚点。'),{code:'XLSX_BOUND_OBJECT',partPath:part});
            if (edit.orthogonal) {
                const cross = coordinate === 'row' ? 'col' : 'row';
                const offset = (local: string) => Number(elementText(anchorCoordinate(local,cross))) + 1;

                const low = offset('from');
                const high = to && behavior !== 'oneCell' ? offset('to') : low;
                if (low > edit.orthogonal.last || high < edit.orthogonal.first) continue;
                if (low < edit.orthogonal.first || high > edit.orthogonal.last) {
                    const last = to ? Number(elementText(to)) : first;
                    if (updated !== first || transformZeroBasedAnchor(last,edit) !== last)
                        throw new Error('局部移位会拆分绘图锚点。');
                    continue;
                }
            }
            if (edit.mutation === 'move' && to && behavior !== 'oneCell') {
                const last = Number(elementText(to));
                if (transformZeroBasedAnchor(last,edit) - last !== updated - first)
                    throw new Error('行列重排会拆分绘图锚点。');
            }
            const points: Partial<Record<'from'|'to',number>>={};
            let moved=false;
            for (const marker of [from, to]) {
                if (!marker) continue;
                const start = Number(elementText(marker));
                const end = marker === to && behavior === 'oneCell' ? start + updated - first : transformZeroBasedAnchor(start, edit);
                if (end >= maximum || end < 0) throw new RangeError('行列编辑会使图形锚点超出工作表。');
                if (end !== start) { setElementText(marker, String(end));moved=true; }
                points[marker===from?'from':'to']=end+1;
            }
            if (moved && (choice || controls.size)) {
                const id=getOoxmlAttribute(findOoxmlElements(anchor,namespace,'cNvPr')[0],'','id');
                const control=id ? controls.get(id) : undefined;
                if (!choice && !control) continue;
                const target=control??model.drawings.find(d=>d.drawingPartPath===part && d.numericId===Number(id));
                if (!target || !('from' in target.anchor)) throw Error('绘图对象缺少可移动的锚点。');
                const changed={...target.anchor};
                if (points.from!==undefined) changed.from={...target.anchor.from,[edit.axis]:points.from};
                if (points.to!==undefined && 'to' in changed) changed.to={...changed.to,[edit.axis]:points.to};
                updatedModel??=parseXlsxWorksheetModel(entries,model.id);
                if (control) {
                    if (control.hidden || control.control?.readOnly) throw Error('隐藏或只读控件不能随行列移动。');
                    moveXlsxBoundObject(entries,model.id,control,updatedModel,changed,undefined,control.anchorSource);
                } else {
                    const pair=cameraPair(entries,part,root,Number(id));
                    moveCameraPair(entries,pair,updatedModel,changed);
                }
            }
        }
        writeXlsxPartTree(entries, part, xml);
    }
}
export function rewriteTableAxisParts(entries: Map<string, Uint8Array>, model: XlsxWorksheetModel, namespace: string, edit: XlsxGridAxisMutationEdit) {
    for (const table of model.tables) {
        if (edit.orthogonal && translatedAxisRange(table.range,edit as Parameters<typeof translatedAxisRange>[1]) === table.range) continue;
        const before = parseXlsxCellRangeReference(table.range);
        const after = transformAnchorReference(table.range, edit);
        if (!after || before.reference === after.reference) continue;
        const xml = readXlsxPartTree(entries, table.partPath);
        const root = xml.children.find(node => node.kind === 'element');
        if (!root) throw new Error('Missing XLSX table root');
        const columns = firstOoxmlElement(root, namespace, 'tableColumns');
        if (!columns) throw new Error('Missing XLSX table column metadata');
        const headers: { cell: string; name: string; }[] = [];
        if (edit.axis === 'column') {
            const nodes = childOoxmlElements(columns, namespace, 'tableColumn');
            if (edit.mutation === 'insert' && edit.start > before.start.column && edit.start <= before.end.column) {
                let cursor = Math.max(0, ...table.columns.map((column) => column.id));
                const names = new Set(table.columns.map((column) => column.name.toLocaleLowerCase()));
                const position = columns.children.indexOf(itemAt(nodes, edit.start - before.start.column));
                for (let offset = 0; offset < edit.count; offset++) {
                    let counter = edit.start + offset - after.start.column + 1;
                    while (names.has(('Column' + counter).toLocaleLowerCase())) counter++;
                    const name = 'Column' + counter;
                    names.add(name.toLocaleLowerCase());
                    columns.children.splice(position + offset, 0, ooxmlElement(ooxmlName(columns.name.prefix, 'tableColumn', namespace), [
                        { name: ooxmlName('', 'id', ''), value: String(++cursor) },
                        { name: ooxmlName('', 'name', ''), value: name },
                    ]));
                    if (table.headerRowCount) headers.push({
                        cell: formatXlsxCellReference({ row: after.start.row, column: edit.start + offset }), name,
                    });
                }
            } else if (edit.mutation === 'delete') {
                const stop = edit.start + edit.count - 1;
                for (const [index, field] of nodes.entries()) {
                    const column = before.start.column + index;
                    if (column >= edit.start && column <= stop) columns.children.splice(columns.children.indexOf(field), 1);
                }
            }
            setOoxmlAttribute(columns, ooxmlName('', 'count', ''), String(childOoxmlElements(columns, namespace, 'tableColumn').length));
        }
        setOoxmlAttribute(root, ooxmlName('', 'ref', ''), after.reference);
        rewriteWorksheetFilterAnchors(root, namespace, edit);
        writeXlsxPartTree(entries, table.partPath, xml);
        for (const {cell, name} of headers) applyXlsxWorksheetTypedCellEdit(entries, {
            sheetId: edit.sheetId, cell, content: { kind: 'inlineString', value: { kind: 'plain', text: name } },
        });
    }
}
function rewriteCrossPartFormulaReferences(entries: Map<string, Uint8Array>, workbook: ReturnType<typeof parseXlsxWorkbookModel>, sheet: ReturnType<typeof parseXlsxWorkbookModel>['sheets'][number], spreadsheetNamespace: string, edit: XlsxGridAxisMutationEdit): void {
    const targetSheetIndex = workbook.sheets.indexOf(sheet as typeof workbook.sheets[number]);
    const owners = relatedFormulaOwners(entries, new Map(workbook.sheets.map((item) => [item.partPath,item.name])));
    const {mutation,range} = referenceTransform(edit);
    const passive=detachedFormulaParts(entries);
    for (const partPath of [...entries.keys()].sort()) {
        if (partPath === sheet.partPath || passive.has(partPath) || isPassiveGridPart(entries,partPath) || partPath === '[Content_Types].xml'
            || !partPath.endsWith('.xml'))
            continue;
        const document = readXlsxPartTree(entries, partPath);
        let changed = false;
        visitFormulaElements(document, (element) => {
            if (element.name.localName==='dataRefs') {
                changed = rewriteConsolidationSources(element as Parameters<typeof rewriteConsolidationSources>[0],sheet.name,ref=>range(ref)?.reference) || changed;
            }
            const scope = partPath === workbook.partPath && element.name.namespaceUri === spreadsheetNamespace && element.name.localName === 'definedName'
                ? getOoxmlAttribute(element, undefined, 'localSheetId')?.trim() : undefined;
            const local = owners.get(partPath)===sheet.name || (Boolean(scope) && Number(scope)===targetSheetIndex);
            changed = rewriteFormulaHost(element, text => rewriteXlsxFormulaGridReferences(text, mutation, {
                targetSheetName: sheet.name, transformUnqualified: local,
            })) || changed;
        });
        if (changed){
            syncCameraReferences(entries,partPath,document);
            writeXlsxPartTree(entries, partPath, document);
        }
    }
}
function validateEdit(edit: XlsxGridAxisMutationEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.axis !== 'row' && edit.axis !== 'column') {
        throw new TypeError(`XLSX grid axis is invalid: ${edit.axis}`);
    }
    if (edit.mutation !== 'insert' && edit.mutation !== 'delete' && edit.mutation !== 'move') {
        throw new TypeError(`XLSX grid-axis mutation is invalid: ${edit.mutation}`);
    }
    const maximum = edit.axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
    if (!Number.isSafeInteger(edit.start) || edit.start < 1 || edit.start > maximum) {
        throw new RangeError(`XLSX ${edit.axis} start is outside 1:${maximum}: ${edit.start}`);
    }
    if (!Number.isSafeInteger(edit.count) || edit.count < 1 || edit.count > maximum) {
        throw new RangeError(`XLSX ${edit.axis} count is outside 1:${maximum}: ${edit.count}`);
    }
    if (edit.start + edit.count - 1 > maximum) {
        throw new RangeError(`XLSX ${edit.axis} mutation range exceeds ${maximum}: ${edit.start}+${edit.count}`);
    }
    if (edit.overwrite !== undefined && typeof edit.overwrite !== 'boolean')
        throw new TypeError('XLSX axis overwrite must be a boolean');
    if (edit.overwrite && edit.before!==undefined && edit.before + edit.count - 1 > maximum)
        throw new RangeError('行列覆盖范围超出工作表。');
    if (edit.mutation === 'move' && (edit.before===undefined || !Number.isSafeInteger(edit.before) || edit.before < 1 || edit.before > maximum + 1)) {
        throw new RangeError(`XLSX ${edit.axis} move destination is outside 1:${maximum + 1}: ${edit.before}`);
    }
}
function assertInsertionDoesNotOverflow(model: ReturnType<typeof parseXlsxWorksheetModel>, edit: XlsxGridAxisMutationEdit): void {
    if (edit.mutation !== 'insert')
        return;
    if (edit.axis === 'row') {
        const maximumUsed = model.rows.reduce((maximum, row) => Math.max(maximum, row.index), 0);
        if (maximumUsed >= edit.start && maximumUsed + edit.count > MAX_XLSX_ROW) {
            throw new RangeError(`XLSX row insertion overflows row ${MAX_XLSX_ROW}`);
        }
        return;
    }
    const maximumCell = model.cells.reduce((maximum, cell) => Math.max(maximum, cell.column), 0);
    const maximumColumnProperty = model.columnRanges.reduce((maximum, range) => Math.max(maximum, range.max), 0);
    const maximumUsed = Math.max(maximumCell, maximumColumnProperty);
    if (maximumUsed >= edit.start && maximumUsed + edit.count > MAX_XLSX_COLUMN) {
        throw new RangeError(`XLSX column insertion overflows column ${MAX_XLSX_COLUMN}`);
    }
}
function mutateRows(sheetData: OoxmlXmlElement, namespaceUri: string, edit: XlsxGridAxisMutationEdit): void {
    const positions = edit.mutation === 'move' ? new Map<OoxmlXmlElement, number>() : undefined;
    for (const { element: row, index } of resolveXlsxRows(sheetData, namespaceUri)) {
        const next = transformXlsxGridItem(index,edit);
        if (next === undefined) {
            sheetData.children.splice(sheetData.children.indexOf(row), 1);
            continue;
        }
        if (positions) {
            positions.set(row,next);
            setOoxmlAttribute(row,ooxmlName('','r',''),String(next));
        }
        if (next === index)
            continue;
        setOoxmlAttribute(row, ooxmlName('', 'r', ''), String(next));
        for (const cell of childOoxmlElements(row, namespaceUri, 'c')) {
            const raw = getOoxmlAttribute(cell, undefined, 'r');
            if (!raw)
                continue;
            const column = /^([A-Z]+)[1-9]\d*$/iu.exec(raw)?.[1];
            if (!column)
                throw new Error(`XLSX cell reference is invalid during row mutation: ${raw}`);
            setOoxmlAttribute(cell, ooxmlName('', 'r', ''), `${column.toUpperCase()}${next}`);
        }
    }
    if (positions?.size) reorderAxisNodes(sheetData,positions);
}
function mutateCellsByColumn(sheetData: OoxmlXmlElement, namespaceUri: string, edit: XlsxGridAxisMutationEdit): void {
    for (const { element: row, index: rowIndex } of resolveXlsxRows(sheetData, namespaceUri)) {
        // Removing the last cell may drop a row. An implicit index on
        // its successor must still refer to the original worksheet row.
        if (edit.mutation === 'delete' && getOoxmlAttribute(row,undefined,'r')===undefined)
            setOoxmlAttribute(row,ooxmlName('','r',''),String(rowIndex));
        const positions = edit.mutation === 'move' ? new Map<OoxmlXmlElement, number>() : undefined;
        for (const { element: cell, reference } of resolveXlsxCells(row, rowIndex, namespaceUri)) {
            const next = transformXlsxGridItem(reference.column,edit);
            if (next === undefined) {
                row.children.splice(row.children.indexOf(cell), 1);
                continue;
            }
            positions?.set(cell,next);
            if (next !== reference.column || positions) {
                setOoxmlAttribute(cell, ooxmlName('', 'r', ''), formatXlsxCellReference({
                    column: next,
                    row: rowIndex,
                }));
            }
        }
        if (positions?.size) reorderAxisNodes(row,positions);
        setOoxmlAttribute(row, ooxmlName('', 'spans', ''), undefined);
        if (xlsxRowHasNoSemanticContent(row))
            sheetData.children.splice(sheetData.children.indexOf(row), 1);
    }
}
function reorderAxisNodes(parent: OoxmlXmlElement,positions: Map<OoxmlXmlNode, number>) {
    const ordered = [...positions].sort(([,left],[,right]) => left - right).map(([node])=>node);
    let next = 0;
    parent.children = parent.children.map(node => positions.has(node) ? itemAt(ordered,next++) : node);
}
function mutateColumnProperties(root: OoxmlXmlElement, namespaceUri: string, edit: XlsxGridAxisMutationEdit): void {
    rewriteWorksheetColumns(root, namespaceUri, [], index => transformXlsxGridItem(index, edit));
}
