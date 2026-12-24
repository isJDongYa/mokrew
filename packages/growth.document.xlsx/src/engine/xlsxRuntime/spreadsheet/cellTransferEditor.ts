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
import type {
  WorksheetXmlContext, XlsxCellPasteKind, XlsxCellTransfer, XlsxCommentAnchorEdit,
  XlsxConditionalFormattingRuleModel, XlsxCopyCellEdit, XlsxDataValidationModel, XlsxMoveCellEdit,
  XlsxRichStringEdit, XlsxRichStringModel, XlsxSetDataValidationEdit, XlsxSetSparklineGroupEdit,
  XlsxSparklineGroupModel, XlsxSparklineModel, XlsxWorkbookSheetModel, XlsxWorksheetCellModel,
  XlsxWorksheetCommentModel, XlsxWorksheetHyperlinkModel,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference, } from './cellReference.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { compactXlsxCellMetadata, copyXlsxCellMetadataAttributes, } from './metadataEditor.js';
import { parseXlsxMetadataModel, xlsxMetadataBlock } from './metadata.js';
import { inspectXlsxPackage } from './package.js';
import { compactXlsxValueMetadata } from './richValueEditor.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { selectedSheetData, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxDeleteHyperlinkEdit, applyXlsxSetHyperlinkEdit, } from './hyperlinkEditor.js';
import { applyXlsxDeleteCommentEdit, applyXlsxSetCommentEdit, } from './commentEditor.js';
import { applyXlsxCopyThreadEdit, applyXlsxDeleteThreadedCommentEdit } from './threadedCommentEditor.js';
import { applyXlsxDeleteDataValidationEdit, applyXlsxSetDataValidationEdit, } from './dataValidationEditor.js';
import { applyXlsxDeleteConditionalFormattingRuleEdit, applyXlsxSetConditionalFormattingRuleEdit, } from './conditionalFormattingEditor.js';
import { applyXlsxDeleteSparklineGroupEdit, applyXlsxSetSparklineGroupEdit, } from './sparklineEditor.js';
/** Copies one cell with explicit paste semantics and metadataType propagation. */
type TransferOptions = {deferRangeRules?:boolean; deferConditionalFormatting?:boolean};
export function applyXlsxCopyCellEdit(entries: Map<string, Uint8Array>, edit: XlsxCopyCellEdit, options: TransferOptions = {}): readonly string[] {
    return applyXlsxCellTransfer(entries, { ...edit, kind: 'copy' }, options);
}
/** Moves one complete cell; metadata follows the cell and is removed at source. */
export function applyXlsxMoveCellEdit(entries: Map<string, Uint8Array>, edit: XlsxMoveCellEdit, options: TransferOptions = {}): readonly string[] {
    return applyXlsxCellTransfer(entries, { ...edit, kind: 'move' }, options);
}
function applyXlsxCellTransfer(entries: Map<string, Uint8Array>, edit: XlsxCellTransfer, options: TransferOptions = {}): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    validateTransfer(edit);
    if (edit.sourceSheetId === edit.destinationSheetId && edit.sourceCell === edit.destinationCell) {
        return Object.freeze([]);
    }
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sourceSheet = editableWorksheet(workbook.sheets, edit.sourceSheetId, 'source');
    const destinationSheet = editableWorksheet(workbook.sheets, edit.destinationSheetId, 'destination');
    const sourceModel = parseXlsxWorksheetModel(entries, sourceSheet.id);
    const destinationModel = sourceSheet.id === destinationSheet.id
        ? sourceModel
        : parseXlsxWorksheetModel(entries, destinationSheet.id);
    const sourceCellModel = sourceModel.cells.find(({ reference }) => reference === edit.sourceCell);
    const destinationCellModel = destinationModel.cells.find(({ reference }) => reference === edit.destinationCell);
    if (edit.kind === 'copy' && edit.paste === 'validation') {
        applyAssociatedDataValidationTransfer(entries, edit, sourceModel, destinationModel);
        return Object.freeze(diffXlsxPartState(before, entries));
    }
    assertFormulaGroupSafety(edit, sourceCellModel, destinationCellModel);
    if (edit.kind === 'move')
        assertMetadataAdjustmentSafety(entries, sourceCellModel, edit.sourceCell);
    const contexts = new Map<string, WorksheetXmlContext>();
    const sourceContext = worksheetContext(entries, sourceSheet, inspection.profile.spreadsheetml);
    contexts.set(sourceSheet.partPath, sourceContext);
    const destinationContext = sourceSheet.partPath === destinationSheet.partPath
        ? sourceContext
        : worksheetContext(entries, destinationSheet, inspection.profile.spreadsheetml);
    contexts.set(destinationSheet.partPath, destinationContext);
    const sourceReference = parseXlsxCellReference(edit.sourceCell);
    const destinationReference = parseXlsxCellReference(edit.destinationCell);
    const sourceElement = findCell(sourceContext, sourceReference);
    const sourceSnapshot = sourceElement ? cloneOoxmlNode(sourceElement) : undefined;
    const destinationElementBefore = findCell(destinationContext, destinationReference);
    const destinationSnapshot = destinationElementBefore ? cloneOoxmlNode(destinationElementBefore) : undefined;
    const destinationRow = ensureXlsxRow(destinationContext.sheetData, inspection.profile.spreadsheetml, destinationReference.row);
    const destinationElement = ensureXlsxCell(destinationRow, inspection.profile.spreadsheetml, destinationReference);
    if (edit.kind === 'move') {
        replaceEntireCell(destinationElement, sourceSnapshot, edit.destinationCell);
        removeCellElement(sourceContext, sourceElement, inspection.profile.spreadsheetml);
        if (findCell(sourceContext, sourceReference)) {
            throw new Error(`XLSX source cell was not removed during move: ${edit.sourceCell}`);
        }
    }
    else {
        applyCopiedPayload(destinationElement, sourceSnapshot, edit.paste, sourceReference, destinationReference, inspection.profile.spreadsheetml);
        const metadata = parseXlsxMetadataModel(entries);
        if (metadata) {
            const metadataDocument = readXlsxPartTree(entries, metadata.partPath);
            const metadataRoot = requiredRoot(metadataDocument, inspection.profile.spreadsheetml, 'metadata', metadata.partPath);
            copyXlsxCellMetadataAttributes(sourceSnapshot, destinationSnapshot, destinationElement, metadata, metadataRoot, edit.paste);
            writeXlsxPartTree(entries, metadata.partPath, metadataDocument);
        }
    }
    if (sourceSnapshot && sourceContext !== destinationContext && (edit.kind === 'move' || edit.paste !== 'formats')) {
        retainTransferredNamespaces(sourceContext, sourceReference, destinationContext, destinationRow, destinationElement);
    }
    for (const context of contexts.values()) {
        pruneEmptyCellsAndRows(context.sheetData, inspection.profile.spreadsheetml);
        updateXlsxWorksheetDimension(context.root, context.sheetData, inspection.profile.spreadsheetml);
        writeXlsxPartTree(entries, context.sheet.partPath, context.document);
    }
    if (parseXlsxMetadataModel(entries)) {
        compactXlsxCellMetadata(entries);
        const metadata = parseXlsxMetadataModel(entries);
        if (metadata)
            compactXlsxValueMetadata(entries, metadata);
    }
    applyAssociatedHyperlinkTransfer(entries, edit, sourceModel, destinationModel);
    applyAssociatedCommentTransfer(entries, edit, sourceModel, destinationModel);
    if (!options.deferRangeRules) applyAssociatedDataValidationTransfer(entries, edit, sourceModel, destinationModel);
    if (!options.deferRangeRules && !options.deferConditionalFormatting) {
        applyAssociatedConditionalFormattingTransfer(entries, edit, sourceModel, destinationModel);
    }
    applyAssociatedSparklineTransfer(entries, edit, sourceModel, destinationModel);
    const verifiedSource = parseXlsxWorksheetModel(entries, sourceSheet.id);
    if (edit.kind === 'move' && verifiedSource.cells.some(({ reference }) => reference === edit.sourceCell)) {
        throw new Error(`XLSX source cell was restored after metadata compaction: ${edit.sourceCell}`);
    }
    if (destinationSheet.id !== sourceSheet.id)
        parseXlsxWorksheetModel(entries, destinationSheet.id);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function retainTransferredNamespaces(source: WorksheetXmlContext, reference: XlsxCellReference, destination: WorksheetXmlContext, destinationRow: OoxmlXmlElement, destinationCell: OoxmlXmlElement) {
    const row = resolveXlsxRows(source.sheetData, source.root.name.namespaceUri).find(item => item.index === reference.row)?.element;
    const partBindings = (ancestors: readonly (OoxmlXmlElement | undefined)[]) => new Map(ancestors.flatMap((owner) => owner?.attributes
        .filter(attribute => attribute.name.namespaceUri === OOXML_NAMESPACE.xmlns && attribute.name.prefix === 'xmlns')
        .map(attribute => [attribute.name.localName, attribute.value]) ?? []));
    const sourceBindings = partBindings([source.root,source.sheetData,row]);
    const targetBindings = partBindings([destination.root,destination.sheetData,destinationRow,destinationCell]);
    for (const [prefix,namespace] of sourceBindings) {
        if (targetBindings.get(prefix) === namespace || prefix === destinationCell.name.prefix) continue;
        setOoxmlAttribute(destinationCell,ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),namespace);
    }
}
export function applyAssociatedCommentTransfer(entries: Map<string, Uint8Array>, edit: XlsxCellTransfer, sourceModel: ReturnType<typeof parseXlsxWorksheetModel>, destinationModel: ReturnType<typeof parseXlsxWorksheetModel>): void {
    if (edit.kind === 'copy' && edit.paste !== 'all')
        return;
    const source = sourceModel.comments.find(({ reference }) => reference === edit.sourceCell);
    const destination = destinationModel.comments.find(({ reference }) => reference === edit.destinationCell);
    const sourceThread = sourceModel.reviewConversations.find(({ reference }) => reference === edit.sourceCell);
    const destinationThread = destinationModel.reviewConversations.find(({ reference }) => reference === edit.destinationCell);
    if (destinationThread) {
        applyXlsxDeleteThreadedCommentEdit(entries, { sheetId: edit.destinationSheetId,
            commentId: itemAt(destinationThread.messages, 0).id, deleteReplies: true });
    }
    if (sourceThread) {
        if (destination && !destinationThread) applyXlsxDeleteCommentEdit(entries, { sheetId: edit.destinationSheetId, cell: edit.destinationCell });
        applyXlsxCopyThreadEdit(entries, {
            source: sourceThread, sourceNote: source, destinationSheetId: edit.destinationSheetId, destinationCell: edit.destinationCell,
        });
        if (edit.kind === 'move') applyXlsxDeleteThreadedCommentEdit(entries, { sheetId: edit.sourceSheetId,
            commentId: itemAt(sourceThread.messages, 0).id, deleteReplies: true });
        return;
    }
    if (edit.kind === 'move' && source) {
        applyXlsxDeleteCommentEdit(entries, { sheetId: edit.sourceSheetId, cell: edit.sourceCell });
    }
    if (!source) {
        if (destination && !destinationThread) {
            applyXlsxDeleteCommentEdit(entries, { sheetId: edit.destinationSheetId, cell: edit.destinationCell });
        }
        return;
    }
    const sourceReference = parseXlsxCellReference(edit.sourceCell);
    const destinationReference = parseXlsxCellReference(edit.destinationCell);
    applyXlsxSetCommentEdit(entries, {
        sheetId: edit.destinationSheetId,
        cell: edit.destinationCell,
        author: source.author.name,
        text: richStringModelToEdit(source.text),
        ...(source.presentation.kind === 'vml-note' ? {
            visible: source.presentation.visible,
            anchor: translateCommentAnchor(source, destinationReference.column - sourceReference.column, destinationReference.row - sourceReference.row),
        } : {}),
    });
}
function richStringModelToEdit(model: XlsxRichStringModel): XlsxRichStringEdit {
    const common = {
        ...(model.phoneticRuns.length > 0 ? {
            phoneticRuns: model.phoneticRuns.map(({ start, end, text, preserveSpace }) => ({
                start, end, text, preserveSpace,
            })),
        } : {}),
        ...(model.phoneticProperties ? { phoneticProperties: model.phoneticProperties } : {}),
    };
    return model.kind === 'plain'
        ? { kind: 'plain', text: model.text, preserveSpace: model.preserveSpace, ...common }
        : {
            kind: 'rich',
            runs: model.runs.map(({ text, preserveSpace, properties }) => ({
                text,
                preserveSpace,
                ...(properties ? { properties } : {}),
            })),
            ...common,
        };
}
function translateCommentAnchor(comment: XlsxWorksheetCommentModel, columnDelta: number, rowDelta: number): XlsxCommentAnchorEdit {
    if (comment.presentation.kind !== 'vml-note')
        throw new Error('XLSX comment has no translatable VML anchor');
    const translate = (point: typeof comment.presentation.anchor.from) => {
        const column = point.column + columnDelta;
        const row = point.row + rowDelta;
        if (column < 0 || column > 16_383 || row < 0 || row > 1_048_575) {
            throw new RangeError(`XLSX comment anchor translation is outside the worksheet at ${comment.reference}`);
        }
        return { ...point, column, row };
    };
    return {
        from: translate(comment.presentation.anchor.from),
        to: translate(comment.presentation.anchor.to),
        moveWithCells: comment.presentation.moveWithCells,
        sizeWithCells: comment.presentation.sizeWithCells,
    };
}
function applyAssociatedHyperlinkTransfer(entries: Map<string, Uint8Array>, edit: XlsxCellTransfer, sourceModel: ReturnType<typeof parseXlsxWorksheetModel>, destinationModel: ReturnType<typeof parseXlsxWorksheetModel>): void {
    if (edit.kind === 'copy' && edit.paste !== 'all')
        return;
    const sourceReference = parseXlsxCellReference(edit.sourceCell);
    const destinationReference = parseXlsxCellReference(edit.destinationCell);
    const source = hyperlinkAt(sourceModel.hyperlinks, sourceReference);
    const destination = hyperlinkAt(destinationModel.hyperlinks, destinationReference);
    if (edit.kind === 'move' && source && source.startCell !== source.endCell) {
        throw new Error(`XLSX source ${edit.sourceCell} belongs to a multi-cell hyperlink and requires a range transfer`);
    }
    if (destination && destination.reference !== edit.destinationCell && destination !== source) {
        throw new Error(`XLSX destination ${edit.destinationCell} belongs to a multi-cell hyperlink and requires a range transfer`);
    }
    if (edit.kind === 'copy' && source === destination)
        return;
    if (edit.kind === 'move' && source) {
        applyXlsxDeleteHyperlinkEdit(entries, {
            sheetId: edit.sourceSheetId,
            range: source.reference,
        });
    }
    if (!source) {
        if (destination?.reference === edit.destinationCell) {
            applyXlsxDeleteHyperlinkEdit(entries, {
                sheetId: edit.destinationSheetId,
                range: edit.destinationCell,
            });
        }
        return;
    }
    if (source.kind === 'none' || (source.target === undefined && source.location === undefined)) {
        throw new Error(`XLSX hyperlink at ${edit.sourceCell} has no target and cannot be transferred safely`);
    }
    applyXlsxSetHyperlinkEdit(entries, {
        sheetId: edit.destinationSheetId,
        range: edit.destinationCell,
        ...(source.target !== undefined ? { target: source.target } : {}),
        ...(source.location !== undefined ? { location: source.location } : {}),
        ...(source.tooltip !== undefined ? { tooltip: source.tooltip } : {}),
        ...(source.display !== undefined ? { display: source.display } : {}),
    });
}
function hyperlinkAt(hyperlinks: readonly XlsxWorksheetHyperlinkModel[], reference: XlsxCellReference): XlsxWorksheetHyperlinkModel | undefined {
    return hyperlinks.find((hyperlink) => {
        const range = parseXlsxCellRangeReference(hyperlink.reference);
        return reference.row >= range.start.row && reference.row <= range.end.row
            && reference.column >= range.start.column && reference.column <= range.end.column;
    });
}
function applyAssociatedDataValidationTransfer(entries: Map<string, Uint8Array>, edit: XlsxCellTransfer, sourceModel: ReturnType<typeof parseXlsxWorksheetModel>, destinationModel: ReturnType<typeof parseXlsxWorksheetModel>): void {
    if (edit.kind === 'copy' && edit.paste !== 'all' && edit.paste !== 'validation')
        return;
    const sourceReference = parseXlsxCellReference(edit.sourceCell);
    const destinationReference = parseXlsxCellReference(edit.destinationCell);
    const sourceRules = sourceModel.dataValidations.filter(({ ranges }) => xlsxRangesContainCell(ranges, sourceReference));
    const sourceIds = new Set(sourceRules.map(({ id }) => id));
    const destinationRules = destinationModel.dataValidations
        .filter(({ ranges }) => xlsxRangesContainCell(ranges, destinationReference))
        .filter(({ id }) => edit.sourceSheetId !== edit.destinationSheetId || !sourceIds.has(id))
        .sort((left, right) => right.index - left.index);
    for (const destinationRule of destinationRules) {
        const current = findCurrentDataValidation(entries, edit.destinationSheetId, destinationRule, edit.destinationCell);
        if (!current)
            continue;
        const remaining = subtractCellFromXlsxRanges(current.ranges, destinationReference);
        if (remaining.length === 0) {
            applyXlsxDeleteDataValidationEdit(entries, {
                sheetId: edit.destinationSheetId,
                validationId: current.id,
            });
        }
        else {
            applyXlsxSetDataValidationEdit(entries, dataValidationEdit(current, edit.destinationSheetId, remaining));
        }
    }
    for (const original of sourceRules) {
        const current = findCurrentDataValidation(entries, edit.sourceSheetId, original, edit.sourceCell);
        if (!current)
            continue;
        const destinationAlreadyCovered = edit.sourceSheetId === edit.destinationSheetId
            && xlsxRangesContainCell(current.ranges, destinationReference);
        if (edit.kind === 'copy') {
            if (!destinationAlreadyCovered) {
                applyXlsxSetDataValidationEdit(entries, dataValidationEdit(current, edit.destinationSheetId, [edit.destinationCell], null));
            }
            continue;
        }
        const remaining = subtractCellFromXlsxRanges(current.ranges, sourceReference);
        if (destinationAlreadyCovered) {
            if (remaining.length === 0) {
                throw new Error('XLSX data validation move unexpectedly removed its covered destination');
            }
            applyXlsxSetDataValidationEdit(entries, dataValidationEdit(current, edit.sourceSheetId, remaining));
        }
        else if (remaining.length === 0) {
            applyXlsxSetDataValidationEdit(entries, dataValidationEdit(current, edit.destinationSheetId, [edit.destinationCell], edit.sourceSheetId === edit.destinationSheetId ? current.id : null));
            if (edit.sourceSheetId !== edit.destinationSheetId) {
                applyXlsxDeleteDataValidationEdit(entries, {
                    sheetId: edit.sourceSheetId,
                    validationId: current.id,
                });
            }
        }
        else {
            applyXlsxSetDataValidationEdit(entries, dataValidationEdit(current, edit.sourceSheetId, remaining));
            applyXlsxSetDataValidationEdit(entries, dataValidationEdit(current, edit.destinationSheetId, [edit.destinationCell], null));
        }
    }
}
export function dataValidationEdit(model: XlsxDataValidationModel, sheetId: string, ranges: readonly string[], validationId: string | null = model.id): XlsxSetDataValidationEdit {
    const anchor = parseXlsxCellRangeReference(itemAt(model.ranges, 0)).start;
    const destination = parseXlsxCellRangeReference(itemAt(ranges, 0)).start;
    const rowDelta = destination.row - anchor.row;
    const columnDelta = destination.column - anchor.column;
    const translate = (formula: string | undefined) => formula === undefined
        ? undefined
        : translateXlsxFormulaA1References(formula, rowDelta, columnDelta);
    return {
        sheetId,
        ...(validationId !== null ? { validationId } : {}),
        source: model.source,
        ranges,
        type: model.type,
        errorStyle: model.errorStyle,
        imeMode: model.imeMode,
        operator: model.operator,
        allowBlank: model.allowBlank,
        showDropDown: model.showDropDown,
        showInputMessage: model.showInputMessage,
        showErrorMessage: model.showErrorMessage,
        ...(model.errorTitle !== undefined ? { errorTitle: model.errorTitle } : {}),
        ...(model.error !== undefined ? { error: model.error } : {}),
        ...(model.promptTitle !== undefined ? { promptTitle: model.promptTitle } : {}),
        ...(model.prompt !== undefined ? { prompt: model.prompt } : {}),
        ...(model.formula1 !== undefined ? { formula1: translate(model.formula1) } : {}),
        ...(model.formula2 !== undefined ? { formula2: translate(model.formula2) } : {}),
        ...(model.listText !== undefined ? { listText: model.listText } : {}),
        ...(model.referenceState !== undefined ? { referenceState: model.referenceState } : {}),
    };
}
function findCurrentDataValidation(entries: OoxmlArchiveEntries, sheetId: string, original: XlsxDataValidationModel, cell: string): XlsxDataValidationModel | undefined {
    const model = parseXlsxWorksheetModel(entries, sheetId);
    const direct = model.dataValidations.find(({ id }) => id === original.id);
    if (direct && xlsxRangesContainCell(direct.ranges, parseXlsxCellReference(cell)))
        return direct;
    return model.dataValidations.find((candidate) => candidate.source === original.source
        && candidate.type === original.type
        && candidate.formula1 === original.formula1
        && candidate.formula2 === original.formula2
        && xlsxRangesContainCell(candidate.ranges, parseXlsxCellReference(cell)));
}
function applyAssociatedConditionalFormattingTransfer(entries: Map<string, Uint8Array>, edit: XlsxCellTransfer, sourceModel: ReturnType<typeof parseXlsxWorksheetModel>, _destinationModel: ReturnType<typeof parseXlsxWorksheetModel>): void {
    if (edit.kind === 'copy' && edit.paste !== 'all')
        return;
    const sourceReference = parseXlsxCellReference(edit.sourceCell);
    const destinationReference = parseXlsxCellReference(edit.destinationCell);
    const sourceRules = sourceModel.conditionalFormattingRules
        .filter(({ ranges }) => xlsxRangesContainCell(ranges, sourceReference))
        .sort((left, right) => left.priority - right.priority);
    for (const original of sourceRules) {
        const current = parseXlsxWorksheetModel(entries, edit.sourceSheetId)
            .conditionalFormattingRules.find(({ priority }) => priority === original.priority);
        if (!current || !xlsxRangesContainCell(current.ranges, sourceReference))
            continue;
        const destinationAlreadyCovered = edit.sourceSheetId === edit.destinationSheetId
            && xlsxRangesContainCell(current.ranges, destinationReference);
        if (edit.kind === 'copy') {
            if (!destinationAlreadyCovered) {
                createTranslatedConditionalFormattingRule(entries, current, edit.sourceSheetId, edit.destinationSheetId, edit.destinationCell);
            }
            continue;
        }
        const remaining = subtractCellFromXlsxRanges(current.ranges, sourceReference);
        if (destinationAlreadyCovered) {
            if (remaining.length > 0) {
                applyXlsxSetConditionalFormattingRuleEdit(entries, conditionalFormattingTransfer(current, edit.sourceSheetId, remaining));
            }
            else {
                applyXlsxDeleteConditionalFormattingRuleEdit(entries, {
                    sheetId: edit.sourceSheetId,
                    ruleId: current.id,
                });
            }
        }
        else if (remaining.length === 0 && edit.sourceSheetId === edit.destinationSheetId) {
            applyXlsxSetConditionalFormattingRuleEdit(entries, conditionalFormattingTransfer(current, edit.destinationSheetId, [edit.destinationCell], current.id));
        }
        else {
            createTranslatedConditionalFormattingRule(entries, current, edit.sourceSheetId, edit.destinationSheetId, edit.destinationCell);
            if (remaining.length === 0) {
                applyXlsxDeleteConditionalFormattingRuleEdit(entries, {
                    sheetId: edit.sourceSheetId,
                    ruleId: current.id,
                });
            }
            else {
                applyXlsxSetConditionalFormattingRuleEdit(entries, conditionalFormattingTransfer(current, edit.sourceSheetId, remaining));
            }
        }
    }
}
function createTranslatedConditionalFormattingRule(entries: Map<string, Uint8Array>, source: XlsxConditionalFormattingRuleModel, sourceSheetId: string, sheetId: string, destinationCell: string): void {
    const model = parseXlsxWorksheetModel(entries, sheetId);
    const priority = model.conditionalFormattingRules.reduce((maximum, rule) => Math.max(maximum, rule.priority), 0) + 1;
    applyXlsxSetConditionalFormattingRuleEdit(entries, conditionalFormattingTransfer(source, sheetId, [destinationCell], null, priority),
        undefined, undefined, {sheetId: sourceSheetId, rule: source});
}
export function conditionalFormattingTransfer(model: XlsxConditionalFormattingRuleModel, sheetId: string, ranges: readonly string[], ruleId: string | null = model.id, priority = model.priority) {
    if (!model.type)
        throw new Error(`XLSX conditional formatting rule has no transferable type: ${model.id}`);
    // Relative formulas belong to the first sqref, not to the chosen source
    // cell. The anchor can change on both a clipped copy and a split move.
    const anchor = parseXlsxCellRangeReference(itemAt(model.ranges, 0)).start;
    const first = ranges[0];
    if (!first) throw new Error('XLSX conditional formatting requires a destination range');
    const destination = parseXlsxCellRangeReference(first).start;
    const rowDelta = destination.row - anchor.row;
    const columnDelta = destination.column - anchor.column;
    return {
        sheetId,
        ...(ruleId !== null ? { ruleId } : {}),
        ranges,
        pivot: model.pivot,
        type: model.type,
        priority,
        ...(model.dxfId !== undefined ? { dxfId: model.dxfId } : {}),
        stopIfTrue: model.stopIfTrue,
        aboveAverage: model.aboveAverage,
        percent: model.percent,
        bottom: model.bottom,
        ...(model.operator !== undefined ? { operator: model.operator } : {}),
        ...(model.text !== undefined ? { text: model.text } : {}),
        ...(model.timePeriod !== undefined ? { timePeriod: model.timePeriod } : {}),
        ...(model.rank !== undefined ? { rank: model.rank } : {}),
        ...(model.stdDev !== undefined ? { stdDev: model.stdDev } : {}),
        equalAverage: model.equalAverage,
        formulas: model.formulas.map((formula: string) => translateXlsxFormulaA1References(formula, rowDelta, columnDelta)),
        ...(model.visual ? { visual: { ...model.visual, thresholds: model.visual.thresholds.map((threshold) =>
            threshold.type === 'formula' && typeof threshold.value === 'string'
                ? { ...threshold, value: translateXlsxFormulaA1References(threshold.value, rowDelta, columnDelta) }
                : threshold) } } : {}),
    };
}
function applyAssociatedSparklineTransfer(entries: Map<string, Uint8Array>, edit: XlsxCellTransfer, sourceModel: ReturnType<typeof parseXlsxWorksheetModel>, destinationModel: ReturnType<typeof parseXlsxWorksheetModel>): void {
    if (edit.kind === 'copy' && edit.paste !== 'all')
        return;
    const sourceSparkline = sourceModel.sparklines.find(({ targetCell }) => targetCell === edit.sourceCell);
    const originalDestinationSparkline = destinationModel.sparklines
        .find(({ targetCell }) => targetCell === edit.destinationCell);
    if (originalDestinationSparkline
        && !(edit.sourceSheetId === edit.destinationSheetId && originalDestinationSparkline.id === sourceSparkline?.id)) {
        removeSparkline(entries, edit.destinationSheetId, originalDestinationSparkline.targetCell);
    }
    if (!sourceSparkline)
        return;
    const currentSourceModel = parseXlsxWorksheetModel(entries, edit.sourceSheetId);
    const currentSourceSparkline = currentSourceModel.sparklines
        .find(({ targetCell }) => targetCell === edit.sourceCell);
    if (!currentSourceSparkline)
        return;
    const currentSourceGroup = currentSourceModel.sparklineGroups
        .find(({ id }) => id === currentSourceSparkline.groupId);
        if (!currentSourceGroup) throw new Error('Missing source sparkline group');
    const sourceGroupItems = sparklineItems(currentSourceModel, currentSourceGroup);
    const sourceReference = parseXlsxCellReference(edit.sourceCell);
    const destinationReference = parseXlsxCellReference(edit.destinationCell);
    const rowDelta = destinationReference.row - sourceReference.row;
    const columnDelta = destinationReference.column - sourceReference.column;
    if (edit.sourceSheetId === edit.destinationSheetId) {
        const destinationAlreadyCovered = sourceGroupItems.some(({ targetCell }) => targetCell === edit.destinationCell);
        if (destinationAlreadyCovered) {
            if (edit.kind === 'move' && edit.sourceCell !== edit.destinationCell) {
                const remaining = sourceGroupItems.filter(({ targetCell }) => targetCell !== edit.sourceCell);
                if (remaining.length === 0) {
                    applyXlsxDeleteSparklineGroupEdit(entries, {
                        sheetId: edit.sourceSheetId,
                        groupId: currentSourceGroup.id,
                    });
                }
                else {
                    applyXlsxSetSparklineGroupEdit(entries, sparklineGroupEdit(currentSourceGroup, edit.sourceSheetId, remaining));
                }
            }
            return;
        }
        const transferred = {
            ...(currentSourceSparkline.dataFormula !== undefined ? {
                dataFormula: edit.kind === 'copy'
                    ? translateXlsxFormulaA1References(currentSourceSparkline.dataFormula, rowDelta, columnDelta)
                    : currentSourceSparkline.dataFormula,
            } : {}),
            targetCell: edit.destinationCell,
            referenceState: currentSourceSparkline.referenceState,
        };
        const items = edit.kind === 'copy'
            ? [...sourceGroupItems, transferred]
            : sourceGroupItems.map((item) => item.targetCell === edit.sourceCell ? transferred : item);
        applyXlsxSetSparklineGroupEdit(entries, sparklineGroupEdit(currentSourceGroup, edit.sourceSheetId, items));
        return;
    }
    const transferred = {
        ...(currentSourceSparkline.dataFormula !== undefined ? {
            dataFormula: edit.kind === 'copy'
                ? translateXlsxFormulaA1References(currentSourceSparkline.dataFormula, rowDelta, columnDelta)
                : currentSourceSparkline.dataFormula,
        } : {}),
        targetCell: edit.destinationCell,
        referenceState: currentSourceSparkline.referenceState,
    };
    if (edit.kind === 'move')
        removeSparkline(entries, edit.sourceSheetId, edit.sourceCell);
    applyXlsxSetSparklineGroupEdit(entries, sparklineGroupEdit(currentSourceGroup, edit.destinationSheetId, [transferred], null, edit.kind === 'copy' ? rowDelta : 0, edit.kind === 'copy' ? columnDelta : 0));
}
function removeSparkline(entries: Map<string, Uint8Array>, sheetId: string, targetCell: string): void {
    const model = parseXlsxWorksheetModel(entries, sheetId);
    const sparkline = model.sparklines.find((candidate) => candidate.targetCell === targetCell);
    if (!sparkline)
        return;
    const group = model.sparklineGroups.find(({ id }) => id === sparkline.groupId);
    if (!group) throw new Error('Missing destination sparkline group');
    const remaining = sparklineItems(model, group).filter((item) => item.targetCell !== targetCell);
    if (remaining.length === 0) {
        applyXlsxDeleteSparklineGroupEdit(entries, { sheetId, groupId: group.id });
    }
    else {
        applyXlsxSetSparklineGroupEdit(entries, sparklineGroupEdit(group, sheetId, remaining));
    }
}
function sparklineItems(model: ReturnType<typeof parseXlsxWorksheetModel>, group: XlsxSparklineGroupModel): Array<{
  dataFormula?: string;
  targetCell: string;
  referenceState: XlsxSparklineModel['referenceState'];
}> {
    return model.sparklines.filter(({ groupId }) => groupId === group.id).map((sparkline) => ({
        ...(sparkline.dataFormula !== undefined ? { dataFormula: sparkline.dataFormula } : {}),
        targetCell: sparkline.targetCell,
        referenceState: sparkline.referenceState,
    }));
}
function sparklineGroupEdit(group: XlsxSparklineGroupModel, sheetId: string, sparklines: XlsxSetSparklineGroupEdit['sparklines'], groupId: string | null = group.id, dateFormulaRowDelta = 0, dateFormulaColumnDelta = 0): XlsxSetSparklineGroupEdit {
    return {
        sheetId,
        ...(groupId !== null ? { groupId } : {}),
        type: group.type,
        ...(group.manualMax !== undefined ? { manualMax: group.manualMax } : {}),
        ...(group.manualMin !== undefined ? { manualMin: group.manualMin } : {}),
        lineWeight: group.lineWeight,
        dateAxis: group.dateAxis,
        ...(group.dateAxisFormula !== undefined ? {
            dateAxisFormula: translateXlsxFormulaA1References(group.dateAxisFormula, dateFormulaRowDelta, dateFormulaColumnDelta),
        } : {}),
        displayEmptyCellsAs: group.displayEmptyCellsAs,
        markers: group.markers,
        high: group.high,
        low: group.low,
        first: group.first,
        last: group.last,
        negative: group.negative,
        displayXAxis: group.displayXAxis,
        displayHidden: group.displayHidden,
        minAxisType: group.minAxisType,
        maxAxisType: group.maxAxisType,
        rightToLeft: group.rightToLeft,
        colors: group.colors,
        sparklines,
    };
}
function xlsxRangesContainCell(ranges: readonly string[], cell: XlsxCellReference): boolean {
    return ranges.some((value) => {
        const range = parseXlsxCellRangeReference(value);
        return cell.column >= range.start.column && cell.column <= range.end.column
            && cell.row >= range.start.row && cell.row <= range.end.row;
    });
}
function subtractCellFromXlsxRanges(ranges: readonly string[], cell: XlsxCellReference): readonly string[] {
    const output: string[] = [];
    for (const value of ranges) {
        const range = parseXlsxCellRangeReference(value);
        if (cell.column < range.start.column || cell.column > range.end.column
            || cell.row < range.start.row || cell.row > range.end.row) {
            output.push(range.reference);
            continue;
        }
        if (range.start.row < cell.row) {
            output.push(formatRectangularXlsxRange(range.start.column, range.start.row, range.end.column, cell.row - 1));
        }
        if (range.start.column < cell.column) {
            output.push(formatRectangularXlsxRange(range.start.column, cell.row, cell.column - 1, cell.row));
        }
        if (cell.column < range.end.column) {
            output.push(formatRectangularXlsxRange(cell.column + 1, cell.row, range.end.column, cell.row));
        }
        if (cell.row < range.end.row) {
            output.push(formatRectangularXlsxRange(range.start.column, cell.row + 1, range.end.column, range.end.row));
        }
    }
    return Object.freeze([...new Set(output)]);
}
function formatRectangularXlsxRange(startColumn: number, startRow: number, endColumn: number, endRow: number): string {
    const start = formatXlsxCellReference({ column: startColumn, row: startRow });
    const end = formatXlsxCellReference({ column: endColumn, row: endRow });
    return start === end ? start : `${start}:${end}`;
}
function validateTransfer(edit: XlsxCellTransfer): void {
    if (!edit.sourceSheetId || !edit.destinationSheetId) {
        throw new TypeError('XLSX source and destination sheetId must not be empty');
    }
    parseXlsxCellReference(edit.sourceCell);
    parseXlsxCellReference(edit.destinationCell);
    if (edit.kind === 'copy'
        && !['all', 'formulas', 'values', 'formats', 'validation'].includes(edit.paste)) {
        throw new TypeError(`XLSX cell paste kind is invalid: ${edit.paste}`);
    }
}
function editableWorksheet(sheets: readonly XlsxWorkbookSheetModel[], sheetId: string, role: 'source' | 'destination'): XlsxWorkbookSheetModel {
    const sheet = sheets.find(({ id }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX ${role} worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet' || sheet.capabilities.content !== 'grid-read-write') {
        throw new Error(`XLSX ${role} ${sheet.kind} ${sheet.name} does not expose an editable cell grid`);
    }
    return sheet;
}
function assertFormulaGroupSafety(edit: XlsxCellTransfer, source: XlsxWorksheetCellModel | undefined, destination: XlsxWorksheetCellModel | undefined): void {
    const changesContent = edit.kind === 'move' || edit.paste !== 'formats';
    if (changesContent && formulaGroup(destination)) {
        throw new Error(`XLSX destination ${edit.destinationCell} belongs to a formula group and requires a range transfer`);
    }
    const copiesFormula = edit.kind === 'move' || edit.paste === 'all' || edit.paste === 'formulas';
    if (copiesFormula && formulaGroup(source)) {
        throw new Error(`XLSX source ${edit.sourceCell} belongs to a shared formula or formula group and requires a range transfer`);
    }
}
function formulaGroup(cell: XlsxWorksheetCellModel | undefined): boolean {
    return Boolean(cell?.formulaMembership || (cell?.formula && cell.formula.kind !== 'normal'));
}
function assertMetadataAdjustmentSafety(entries: Map<string, Uint8Array>, cell: XlsxWorksheetCellModel | undefined, address: string): void {
    if (!cell)
        return;
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata)
        return;
    const blocks = [
        xlsxMetadataBlock(metadata.cellMetadata, cell.cellMetadataIndex),
        xlsxMetadataBlock(metadata.valueMetadata, cell.valueMetadataIndex),
    ].filter((block) => block !== undefined);
    const requiringAdjustment = blocks.flatMap(({ records }) => records)
        .filter(({ type }) => type.behaviors.adjust)
        .map(({ type }) => type.name);
    if (requiringAdjustment.length > 0) {
        throw new Error(`XLSX ${address} metadata requires a location-adjustment handler before move: ${[...new Set(requiringAdjustment)].join(', ')}`);
    }
}
function worksheetContext(entries: Map<string, Uint8Array>, sheet: XlsxWorkbookSheetModel, namespaceUri: string): WorksheetXmlContext {
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = requiredRoot(document, namespaceUri, 'worksheet', sheet.partPath);
    const sheetData = selectedSheetData(root, namespaceUri);
    if (!sheetData)
        throw new Error(`XLSX worksheet has no sheetData: ${sheet.partPath}`);
    return { sheet, document, root, sheetData };
}
function findCell(context: WorksheetXmlContext, reference: XlsxCellReference): OoxmlXmlElement | undefined {
    const row = resolveXlsxRows(context.sheetData, context.root.name.namespaceUri)
        .find(({ index }) => index === reference.row);
    return row && resolveXlsxCells(row.element, row.index, context.root.name.namespaceUri)
        .find(({ reference: candidate }) => candidate.column === reference.column)?.element;
}
function replaceEntireCell(destination: OoxmlXmlElement, source: OoxmlXmlElement | undefined, destinationAddress: string): void {
    const clone = source ? cloneOoxmlNode(source) : undefined;
    destination.attributes = clone?.attributes ?? [];
    destination.children = clone?.children ?? [];
    setOoxmlAttribute(destination, ooxmlName('', 'r', ''), destinationAddress);
}
function applyCopiedPayload(destination: OoxmlXmlElement, source: OoxmlXmlElement | undefined, paste: XlsxCellPasteKind, sourceReference: XlsxCellReference, destinationReference: XlsxCellReference, namespaceUri: string): void {
    if (paste === 'all') {
        replaceEntireCell(destination, source, formatXlsxCellReference(destinationReference));
        translateNormalFormula(destination, destinationReference.row - sourceReference.row, destinationReference.column - sourceReference.column, namespaceUri);
        return;
    }
    if (paste === 'formats') {
        copyAttribute(source, destination, 's');
        copyAttribute(source, destination, 'ph');
        return;
    }
    const sourceFormula = source && childOoxmlElements(source, namespaceUri, 'f')[0];
    const includeFormula = paste === 'formulas' && Boolean(sourceFormula);
    destination.children = destination.children.filter((node) => !isCellPayloadNode(node, namespaceUri));
    const payload = source?.children
        .filter((node) => isCopiedPayloadNode(node, namespaceUri, includeFormula))
        .map((node) => cloneOoxmlNode(node)) ?? [];
    const extensionIndex = destination.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri && node.name.localName === 'extLst');
    destination.children.splice(extensionIndex < 0 ? destination.children.length : extensionIndex, 0, ...payload);
    copyAttribute(source, destination, 't');
    if (includeFormula) {
        translateNormalFormula(destination, destinationReference.row - sourceReference.row, destinationReference.column - sourceReference.column, namespaceUri);
    }
}
function isCellPayloadNode(node: OoxmlXmlNode, namespaceUri: string): boolean {
    return node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (node.name.localName === 'f' || node.name.localName === 'v' || node.name.localName === 'is');
}
function isCopiedPayloadNode(node: OoxmlXmlNode, namespaceUri: string, includeFormula: boolean): boolean {
    return node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (node.name.localName === 'v' || node.name.localName === 'is'
            || (includeFormula && node.name.localName === 'f'));
}
function copyAttribute(source: OoxmlXmlElement | undefined, destination: OoxmlXmlElement, name: 's' | 'ph' | 't'): void {
    setOoxmlAttribute(destination, ooxmlName('', name, ''), source ? getOoxmlAttribute(source, undefined, name) : undefined);
}
function translateNormalFormula(cell: OoxmlXmlElement, rowDelta: number, columnDelta: number, namespaceUri: string): void {
    const formula = childOoxmlElements(cell, namespaceUri, 'f')[0];
    if (!formula)
        return;
    for (const child of formula.children) {
        if (child.kind === 'text' || child.kind === 'cdata') {
            child.value = translateXlsxFormulaA1References(child.value, rowDelta, columnDelta);
        }
    }
}
function removeCellElement(context: WorksheetXmlContext, cell: OoxmlXmlElement | undefined, namespaceUri: string): void {
    if (!cell)
        return;
    for (const { element: row } of resolveXlsxRows(context.sheetData, namespaceUri)) {
        const index = row.children.indexOf(cell);
        if (index < 0)
            continue;
        row.children.splice(index, 1);
        return;
    }
}
function pruneEmptyCellsAndRows(sheetData: OoxmlXmlElement, namespaceUri: string): void {
    for (const { element: row, index } of resolveXlsxRows(sheetData, namespaceUri)) {
        for (const { element: cell } of resolveXlsxCells(row, index, namespaceUri)) {
            if (xlsxCellHasNoSemanticContent(cell))
                row.children.splice(row.children.indexOf(cell), 1);
        }
        if (xlsxRowHasNoSemanticContent(row))
            sheetData.children.splice(sheetData.children.indexOf(row), 1);
    }
}
function requiredRoot(document: OoxmlXmlDocument, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
