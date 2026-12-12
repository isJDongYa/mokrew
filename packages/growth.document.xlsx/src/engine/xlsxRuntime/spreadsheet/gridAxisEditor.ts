// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/gridAxisEditor.mjs
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { retainXlsxRuleIdentities } from './rangeMoveRules.js';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, visitOoxmlElements, } from '@mokrew/document/opc/ooxml/xmlAst';
import { MAX_XLSX_COLUMN, MAX_XLSX_ROW, formatXlsxCellReference, parseXlsxCellRangeReference, } from './cellReference.js';
import { compactXlsxCellMetadata } from './metadataEditor.js';
import { parseXlsxMetadataModel } from './metadata.js';
import { inspectXlsxPackage } from './package.js';
import { compactXlsxValueMetadata } from './richValueEditor.js';
import { compactXlsxSharedStrings } from './sharedStrings.js';
import { rewriteXlsxFormulaGridReferences } from './formulaReferences.js';
import { createXlsxReferenceTransform, transformXlsxGridCoordinate } from './referenceTransform.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { applyXlsxDeleteHyperlinkEdit } from './hyperlinkEditor.js';
import { applyXlsxDeleteCommentEdit } from './commentEditor.js';
import { applyXlsxDeleteTableEdit } from './tableEditor.js';
import { applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
import { findXlsxVmlNoteClients } from './comments.js';
import { XLSX_DATA_VALIDATION_X14_NAMESPACE, XLSX_DATA_VALIDATION_XM_NAMESPACE, } from './dataValidation.js';
import { resolveXlsxCells, resolveXlsxRows, ensureXlsxCell, ensureXlsxRow, updateXlsxWorksheetDimension, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
/**
 * Inserts or deletes complete worksheet rows/columns in the sparse XML grid.
 * Semantic reference owners are deliberately handled by the following address-
 * transform layer; this function owns physical row/c and column-format records.
 */
export function applyXlsxGridAxisMutationEdit(entries, edit) {
    const before = snapshotXlsxPartState(entries);
    validateEdit(edit);
    if (edit.mutation === 'move' && edit.before >= edit.start && edit.before <= edit.start + edit.count) return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet' || sheet.capabilities.content !== 'grid-read-write') {
        throw new Error(`XLSX ${sheet.kind} ${sheet.name} does not expose an editable cell grid`);
    }
    let model = parseXlsxWorksheetModel(entries, edit.sheetId);
    if (edit.mutation === 'move') assertReorderScope(model,edit);
    assertInsertionDoesNotOverflow(model, edit);
    removeSemanticsDeletedWithAxis(entries, edit, model);
    model = parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || roots[0].name.namespaceUri !== inspection.profile.spreadsheetml
        || roots[0].name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const root = roots[0];
    retainXlsxRuleIdentities(root, model);
    const sheetData = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetData');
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
    if (edit.mutation === 'move') rewriteThreadedReview(entries,model,edit);
    rewriteDrawingAnchors(entries, model, edit);
    rewriteTableAxisParts(entries, model, inspection.profile.spreadsheetml, edit);
    rewriteCrossPartFormulaReferences(entries, workbook, sheet, inspection.profile.spreadsheetml, edit);
    // Moved formulas no longer occupy the addresses listed in the old calculation chain.
    if (workbook.calculationChain) invalidateXlsxCalculationChain(entries);
    compactXlsxSharedStrings(entries);
    if (parseXlsxMetadataModel(entries)) {
        compactXlsxCellMetadata(entries);
        const metadata = parseXlsxMetadataModel(entries);
        if (metadata)
            compactXlsxValueMetadata(entries, metadata);
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function assertReorderScope(model,edit) {
    const first = Math.min(edit.start,edit.before);
    const last = Math.max(edit.start + edit.count,edit.before) - 1;
    const intersects = range => {
        const bounds = typeof range === 'string' ? parseXlsxCellRangeReference(range) : range;
        return bounds.start[edit.axis] <= last && bounds.end[edit.axis] >= first;
    };
    const splitAxis = edit.axis === 'row' ? 'ySplit' : 'xSplit';
    if (model.views.some(view => view.pane?.state.startsWith('frozen') && Number(view.pane[splitAxis]) >= first))
        throw new Error('重排范围包含冻结行列。');
    if (model.autoFilter?.reference && intersects(model.autoFilter.reference) || model.tables.some(table => intersects(table.range)))
        throw new Error('重排范围包含筛选区域或结构化表格。');
    if (model.mergedRanges.some(range => intersects(range.reference))
        || model.cells.some(cell => cell.formula?.range && intersects(cell.formula.range)))
        throw new Error('重排范围包含合并单元格或公式组。');
}

function rewriteThreadedReview(entries, model, edit) {
    for (const part of new Set(model.threadedComments.map(comment => comment.partPath).filter(Boolean))) {
        const xml = readXlsxPartTree(entries,part);
        visitOoxmlElements(xml,node => {
            if (node.name.localName !== 'threadedComment') return;
            const reference = getOoxmlAttribute(node,undefined,'ref');
            if (reference) setOoxmlAttribute(node,ooxmlName('','ref',''),transformAnchorReference(reference,edit).startCell);
        });
        writeXlsxPartTree(entries,part,xml);
    }
}
function removeSemanticsDeletedWithAxis(entries, edit, model) {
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
function relocateDeletedFormulaMasters(sheetData, namespaceUri, model, edit) {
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
const FORMULA_TEXT_ELEMENT_NAMES = new Set([
    'f', 'formula', 'formula1', 'formula2', 'definedName', 'calculatedColumnFormula', 'totalsRowFormula',
]);
function rewriteWorksheetFormulaReferences(root, spreadsheetNamespace, sheetName, edit) {
    const mutation = referenceTransform(edit).mutation;
    visitOoxmlElements(root, (element) => {
        if (FORMULA_TEXT_ELEMENT_NAMES.has(element.name.localName)) {
            for (const child of element.children) {
                if (child.kind !== 'text' && child.kind !== 'cdata')
                    continue;
                child.value = rewriteXlsxFormulaGridReferences(child.value, mutation, {
                    targetSheetName: sheetName,
                    transformUnqualified: true,
                });
            }
        }
        if (element.name.namespaceUri === spreadsheetNamespace && element.name.localName === 'f') {
            for (const name of ['ref', 'r1', 'r2']) {
                const value = getOoxmlAttribute(element, undefined, name);
                if (value === undefined)
                    continue;
                setOoxmlAttribute(element, ooxmlName('', name, ''), rewriteXlsxFormulaGridReferences(value, mutation, { targetSheetName: sheetName, transformUnqualified: true }));
            }
        }
        for (const attribute of element.attributes) {
            if (attribute.name.localName !== 'formula')
                continue;
            attribute.value = rewriteXlsxFormulaGridReferences(attribute.value, mutation, {
                targetSheetName: sheetName,
                transformUnqualified: true,
            });
        }
    });
}
function rewriteWorksheetRangeAnchors(root, spreadsheetNamespace, edit) {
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
    for (const container of [...findOoxmlElements(root, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'dataValidations')]) {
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
    const sparklineGroups = findOoxmlElements(root, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'sparklineGroups');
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
function rewriteWebPublishAnchors(root, spreadsheetNamespace, edit) {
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
function rewriteSmartTagAnchors(root, spreadsheetNamespace, edit) {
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
function rewriteCustomSheetViewAnchors(root, spreadsheetNamespace, edit) {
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
            let ranges = transformSequenceOfReferences(rawRanges, edit);
            if (ranges.length === 0)
                ranges = ['A1'];
            setOoxmlAttribute(selection, ooxmlName('', 'sqref', ''), ranges.join(' '));
            const oldActiveId = Number(getOoxmlAttribute(selection, undefined, 'activeCellId') ?? '0');
            const activeId = Number.isSafeInteger(oldActiveId) ? Math.min(Math.max(0, oldActiveId), ranges.length - 1) : 0;
            setOoxmlAttribute(selection, ooxmlName('', 'activeCellId', ''), String(activeId));
            const rawActive = getOoxmlAttribute(selection, undefined, 'activeCell') ?? 'A1';
            const transformedActive = transformAnchorReference(rawActive, edit);
            const fallback = parseXlsxCellRangeReference(ranges[activeId]).startCell;
            setOoxmlAttribute(selection, ooxmlName('', 'activeCell', ''), transformedActive?.startCell ?? fallback);
        }
        rewritePageBreaks(view, spreadsheetNamespace, edit);
        rewriteWorksheetFilterAnchors(view, spreadsheetNamespace, edit);
    }
}
function rewriteOptionalCellAttribute(element, attribute, edit) {
    const value = getOoxmlAttribute(element, undefined, attribute);
    if (value === undefined)
        return;
    const transformed = transformAnchorReference(value, edit);
    setOoxmlAttribute(element, ooxmlName('', attribute, ''), transformed?.startCell);
}
function rewriteWorksheetFilterAnchors(root, spreadsheetNamespace, edit) {
    const autoFilter = childOoxmlElements(root, spreadsheetNamespace, 'autoFilter')[0];
    if (autoFilter) {
        const rawReference = getOoxmlAttribute(autoFilter, undefined, 'ref');
        let transformedFilter;
        let originalFilter;
        if (rawReference) {
            originalFilter = parseXlsxCellRangeReference(rawReference);
            transformedFilter = transformAnchorReference(rawReference, edit);
            if (!transformedFilter) {
                root.children.splice(root.children.indexOf(autoFilter), 1);
            }
            else {
                setOoxmlAttribute(autoFilter, ooxmlName('', 'ref', ''), transformedFilter.reference);
            }
        }
        if (root.children.includes(autoFilter)) {
            if (edit.axis === 'column' && originalFilter && transformedFilter) {
                for (const column of [...childOoxmlElements(autoFilter, spreadsheetNamespace, 'filterColumn')]) {
                    const rawColumnId = requiredAttribute(column, 'colId', 'filterColumn');
                    if (!/^\d+$/u.test(rawColumnId))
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
function rewriteSortStateAnchors(sortState, spreadsheetNamespace, edit) {
    const transformedState = transformAnchorReference(requiredAttribute(sortState, 'ref', 'sortState'), edit);
    if (!transformedState)
        return false;
    setOoxmlAttribute(sortState, ooxmlName('', 'ref', ''), transformedState.reference);
    for (const condition of [...childOoxmlElements(sortState, spreadsheetNamespace, 'sortCondition')]) {
        const transformed = transformAnchorReference(requiredAttribute(condition, 'ref', 'sortCondition'), edit);
        if (!transformed)
            sortState.children.splice(sortState.children.indexOf(condition), 1);
        else
            setOoxmlAttribute(condition, ooxmlName('', 'ref', ''), transformed.reference);
    }
    return true;
}
function rewriteWorksheetReviewAnchors(root, spreadsheetNamespace, edit) {
    const protectedRanges = childOoxmlElements(root, spreadsheetNamespace, 'protectedRanges')[0];
    if (protectedRanges) {
        for (const range of [...childOoxmlElements(protectedRanges, spreadsheetNamespace, 'protectedRange')]) {
            const transformed = transformSequenceOfReferences(requiredAttribute(range, 'sqref', 'protectedRange'), edit);
            if (transformed.length === 0)
                protectedRanges.children.splice(protectedRanges.children.indexOf(range), 1);
            else
                setOoxmlAttribute(range, ooxmlName('', 'sqref', ''), transformed.join(' '));
        }
        if (childOoxmlElements(protectedRanges, spreadsheetNamespace, 'protectedRange').length === 0) {
            root.children.splice(root.children.indexOf(protectedRanges), 1);
        }
    }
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
    const ignoredErrors = childOoxmlElements(root, spreadsheetNamespace, 'ignoredErrors')[0];
    if (ignoredErrors) {
        for (const error of [...childOoxmlElements(ignoredErrors, spreadsheetNamespace, 'ignoredError')]) {
            const transformed = transformSequenceOfReferences(requiredAttribute(error, 'sqref', 'ignoredError'), edit);
            if (transformed.length === 0)
                ignoredErrors.children.splice(ignoredErrors.children.indexOf(error), 1);
            else
                setOoxmlAttribute(error, ooxmlName('', 'sqref', ''), transformed.join(' '));
        }
        if (childOoxmlElements(ignoredErrors, spreadsheetNamespace, 'ignoredError').length === 0) {
            root.children.splice(root.children.indexOf(ignoredErrors), 1);
        }
    }
}
function booleanXmlAttribute(element, name) {
    const value = getOoxmlAttribute(element, undefined, name);
    return value === '1' || value === 'true';
}
function rewritePageBreaks(root, spreadsheetNamespace, edit) {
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
function transformZeroBasedInterval(min, max, maximum, edit) {
    return referenceTransform(edit).zeroBasedInterval(min, max, maximum);
}
function transformSequenceOfReferences(value, edit) {
    return referenceTransform(edit).sequence(value);
}
function transformAnchorReference(value, edit) {
    return referenceTransform(edit).range(value);
}
function requiredAttribute(element, name, label) {
    const value = getOoxmlAttribute(element, undefined, name);
    if (!value)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function cleanupCountedContainer(root, container, namespaceUri, childName) {
    const remaining = childOoxmlElements(container, namespaceUri, childName);
    if (remaining.length === 0)
        root.children.splice(root.children.indexOf(container), 1);
    else
        setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(remaining.length));
}
function cleanupCountedNestedContainer(root, container, namespaceUri, childName) {
    const remaining = childOoxmlElements(container, namespaceUri, childName);
    if (remaining.length === 0)
        removeNestedElement(root, container);
    else
        setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(remaining.length));
}
function removeNestedElement(root, target) {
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
function pruneEmptyExtensionContainers(root, spreadsheetNamespace) {
    for (const extensionList of [...findOoxmlElements(root, spreadsheetNamespace, 'extLst')]) {
        for (const extension of [...childOoxmlElements(extensionList, spreadsheetNamespace, 'ext')]) {
            if (childOoxmlElements(extension).length === 0)
                extensionList.children.splice(extensionList.children.indexOf(extension), 1);
        }
        if (childOoxmlElements(extensionList).length === 0)
            removeNestedElement(root, extensionList);
    }
}
function elementText(element) {
    let value = '';
    for (const node of element.children)
        if (node.kind === 'text' || node.kind === 'cdata')
            value += node.value;
    return value;
}
function setElementText(element, value) {
    element.children = element.children.filter((node) => node.kind !== 'text' && node.kind !== 'cdata');
    element.children.unshift({ kind: 'text', value });
}
function rewriteCommentParts(entries, model, edit) {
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
                    values[index] = transformZeroBasedAnchor(values[index], edit);
                setElementText(anchor, values.join(', '));
            }
        }
        writeXlsxPartTree(entries, model.legacyDrawingPartPath, document);
    }
}
function transformZeroBasedAnchor(value, edit) {
    return referenceTransform(edit).zeroBasedCoordinate(value);
}
function referenceTransform(edit) {
    return createXlsxReferenceTransform({
        axis: edit.axis,
        mutation: edit.mutation,
        start: edit.start,
        count: edit.count,
        ...(edit.mutation === 'move' ? { before:edit.before } : {}),
    });
}
function vmlChildText(parent, localName) {
    const child = childOoxmlElements(parent, parent.name.namespaceUri, localName)[0];
    return child ? elementText(child).trim() : undefined;
}
function setVmlChildText(parent, localName, value) {
    const child = childOoxmlElements(parent, parent.name.namespaceUri, localName)[0];
    if (!child)
        throw new Error(`XLSX VML Note ${localName} is missing during axis transformation`);
    setElementText(child, value);
}
function rewriteDrawingAnchors(entries, model, edit) {
    const coordinate = edit.axis === 'row' ? 'row' : 'col';
    const maximum = edit.axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
    for (const part of new Set(model.drawings.map(item => item.drawingPartPath))) {
        const xml = readXlsxPartTree(entries, part);
        const root = xml.children.find(node => node.kind === 'element');
        const namespace = root.name.namespaceUri;
        for (const anchor of childOoxmlElements(root, namespace)) {
            const kind = anchor.name.localName;
            const behavior = getOoxmlAttribute(anchor, undefined, 'editAs');
            if (!['oneCellAnchor', 'twoCellAnchor'].includes(kind) || behavior === 'absolute') continue;
            const from = firstOoxmlElement(firstOoxmlElement(anchor, namespace, 'from'), namespace, coordinate);
            const to = kind === 'twoCellAnchor'
                ? firstOoxmlElement(firstOoxmlElement(anchor, namespace, 'to'), namespace, coordinate) : undefined;
            const first = Number(elementText(from));
            const updated = transformZeroBasedAnchor(first, edit);
            if (edit.mutation === 'move' && to && behavior !== 'oneCell') {
                const last = Number(elementText(to));
                if (transformZeroBasedAnchor(last,edit) - last !== updated - first)
                    throw new Error('行列重排会拆分绘图锚点。');
            }
            for (const marker of [from, to]) {
                if (!marker) continue;
                const start = Number(elementText(marker));
                const end = marker === to && behavior === 'oneCell' ? start + updated - first : transformZeroBasedAnchor(start, edit);
                if (end >= maximum || end < 0) throw new RangeError('行列编辑会使图形锚点超出工作表。');
                if (end !== start) setElementText(marker, String(end));
            }
        }
        writeXlsxPartTree(entries, part, xml);
    }
}
function rewriteTableAxisParts(entries, model, namespace, edit) {
    for (const table of model.tables) {
        const before = parseXlsxCellRangeReference(table.range);
        const after = transformAnchorReference(table.range, edit);
        if (!after || before.reference === after.reference) continue;
        const xml = readXlsxPartTree(entries, table.partPath);
        const root = xml.children.find(node => node.kind === 'element');
        const columns = firstOoxmlElement(root, namespace, 'tableColumns');
        const headers = [];
        if (edit.axis === 'column') {
            const nodes = childOoxmlElements(columns, namespace, 'tableColumn');
            if (edit.mutation === 'insert' && edit.start > before.start.column && edit.start <= before.end.column) {
                let cursor = Math.max(0, ...table.columns.map(column => column.id));
                const names = new Set(table.columns.map(column => column.name.toLocaleLowerCase()));
                const position = columns.children.indexOf(nodes[edit.start - before.start.column]);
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
function rewriteCrossPartFormulaReferences(entries, workbook, sheet, spreadsheetNamespace, edit) {
    const targetSheetIndex = workbook.sheets.indexOf(sheet);
    const mutation = referenceTransform(edit).mutation;
    for (const partPath of [...entries.keys()].sort()) {
        if (partPath === sheet.partPath || partPath === '[Content_Types].xml'
            || !partPath.endsWith('.xml'))
            continue;
        const document = readXlsxPartTree(entries, partPath);
        let changed = false;
        visitOoxmlElements(document, (element) => {
            if (FORMULA_TEXT_ELEMENT_NAMES.has(element.name.localName)) {
                const scope = partPath === workbook.partPath && element.name.namespaceUri === spreadsheetNamespace && element.name.localName === 'definedName'
                    ? getOoxmlAttribute(element, undefined, 'localSheetId')?.trim() : undefined;
                const localName = Boolean(scope) && Number(scope) === targetSheetIndex;
                for (const child of element.children) {
                    if (child.kind !== 'text' && child.kind !== 'cdata')
                        continue;
                    const rewritten = rewriteXlsxFormulaGridReferences(child.value, mutation, {
                        targetSheetName: sheet.name,
                        transformUnqualified: localName,
                    });
                    if (rewritten !== child.value) {
                        child.value = rewritten;
                        changed = true;
                    }
                }
            }
            for (const attribute of element.attributes) {
                if (attribute.name.localName !== 'formula')
                    continue;
                const rewritten = rewriteXlsxFormulaGridReferences(attribute.value, mutation, {
                    targetSheetName: sheet.name,
                    transformUnqualified: false,
                });
                if (rewritten !== attribute.value) {
                    attribute.value = rewritten;
                    changed = true;
                }
            }
        });
        if (changed)
            writeXlsxPartTree(entries, partPath, document);
    }
}
function validateEdit(edit) {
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
    if (edit.mutation === 'move' && (!Number.isSafeInteger(edit.before) || edit.before < 1 || edit.before > maximum + 1)) {
        throw new RangeError(`XLSX ${edit.axis} move destination is outside 1:${maximum + 1}: ${edit.before}`);
    }
}
function assertInsertionDoesNotOverflow(model, edit) {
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
function mutateRows(sheetData, namespaceUri, edit) {
    const positions = edit.mutation === 'move' ? new Map() : undefined;
    for (const { element: row, index } of resolveXlsxRows(sheetData, namespaceUri)) {
        const next = transformXlsxGridCoordinate(index,edit);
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
function mutateCellsByColumn(sheetData, namespaceUri, edit) {
    for (const { element: row, index: rowIndex } of resolveXlsxRows(sheetData, namespaceUri)) {
        const positions = edit.mutation === 'move' ? new Map() : undefined;
        for (const { element: cell, reference } of resolveXlsxCells(row, rowIndex, namespaceUri)) {
            const next = transformXlsxGridCoordinate(reference.column,edit);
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
function reorderAxisNodes(parent,positions) {
    const ordered = [...positions.keys()].sort((left,right) => positions.get(left) - positions.get(right));
    let next = 0;
    parent.children = parent.children.map(node => positions.has(node) ? ordered[next++] : node);
}
function mutateColumnProperties(root, namespaceUri, edit) {
    const containers = childOoxmlElements(root, namespaceUri, 'cols');
    if (containers.length > 1)
        throw new Error('XLSX worksheet contains duplicate cols elements');
    const columns = containers[0];
    if (!columns)
        return;
    const effective = new Array(MAX_XLSX_COLUMN + 1);
    for (const column of childOoxmlElements(columns, namespaceUri, 'col')) {
        const min = Number(getOoxmlAttribute(column, undefined, 'min'));
        const max = Number(getOoxmlAttribute(column, undefined, 'max'));
        for (let index = min; index <= max; index += 1)
            effective[index] = column;
    }
    const transformed = new Array(MAX_XLSX_COLUMN + 1);
    for (let index = 1; index <= MAX_XLSX_COLUMN; index += 1) {
        const column = effective[index];
        if (!column)
            continue;
        const next = transformXlsxGridCoordinate(index,edit);
        if (next !== undefined) transformed[next] = column;
    }
    const normalized = normalizeColumns(transformed, columns.name.prefix, namespaceUri);
    const firstIndex = columns.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'col');
    columns.children = columns.children.filter((node) => !(node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'col'));
    columns.children.splice(firstIndex < 0 ? 0 : Math.min(firstIndex, columns.children.length), 0, ...normalized);
    if (normalized.length === 0 && childOoxmlElements(columns).length === 0) {
        root.children.splice(root.children.indexOf(columns), 1);
    }
}
function normalizeColumns(effective, prefix, namespaceUri) {
    const output = [];
    let index = 1;
    while (index <= MAX_XLSX_COLUMN) {
        const candidate = effective[index];
        if (!candidate) {
            index += 1;
            continue;
        }
        const signature = columnSignature(candidate);
        let max = index;
        while (max < MAX_XLSX_COLUMN && effective[max + 1]
            && columnSignature(effective[max + 1]) === signature)
            max += 1;
        const clone = cloneOoxmlNode(candidate);
        const normalized = ooxmlElement(ooxmlName(prefix, 'col', namespaceUri), clone.attributes, clone.children);
        setOoxmlAttribute(normalized, ooxmlName('', 'min', ''), String(index));
        setOoxmlAttribute(normalized, ooxmlName('', 'max', ''), String(max));
        output.push(normalized);
        index = max + 1;
    }
    return output;
}
function columnSignature(element) {
    return JSON.stringify(element.attributes
        .filter(({ name }) => name.localName !== 'min' && name.localName !== 'max')
        .map(({ name, value }) => [name.namespaceUri, name.localName, value])
        .sort((left, right) => JSON.stringify(left).localeCompare(JSON.stringify(right))));
}
