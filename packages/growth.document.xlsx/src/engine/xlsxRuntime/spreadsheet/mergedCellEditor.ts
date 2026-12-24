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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { itemAt } from '@mokrew/contracts/field-values';
import type {MetadataPlan} from './metadataEditor.js';
import type {
  MetadataRecord, OpenWorksheet, XlsxMergeCellsEdit, XlsxMetadataBlockModel, XlsxMetadataModel,
  XlsxUnmergeCellsEdit, XlsxWorksheetCellModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement, XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference, } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { selectedSheetData, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { compactXlsxCellMetadata, internXlsxMetadataBlock, writeXlsxPlannedMetadata, } from './metadataEditor.js';
import { parseXlsxMetadataModel, xlsxMetadataBlock, } from './metadata.js';
import { compactXlsxValueMetadata } from './richValueEditor.js';
const MAX_MERGED_RANGE_CELLS = 100_000;
export function applyXlsxMergeCellsEdit(entries: Map<string, Uint8Array>, edit: XlsxMergeCellsEdit, nativeMetadata?: MetadataPlan): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveEditContext(entries, edit.sheetId);
    const { range, destructive } = describeXlsxMergeRange(context.model, edit.range);
    if (destructive.length > 0 && edit.discardCoveredContent !== true) {
        throw new Error(`XLSX merged-cell range covers cell content (${destructive.map(({ reference }) => reference).join(', ')}); set discardCoveredContent to merge`);
    }
    const worksheet = openWorksheet(entries, context.sheet.partPath, context.inspection.profile.spreadsheetml);
    const sheetData = requiredSheetData(worksheet.root, context.inspection.profile.spreadsheetml, context.sheet.partPath);
    const ns = context.inspection.profile.spreadsheetml;
    // Missing r attributes are defined relative to the previous sibling.
    // Pin the next implicit address when clearing a cell or an entire row.
    let priorRow = 0;
    for (const { element: row, index } of resolveXlsxRows(sheetData, ns)) {
        let priorColumn = 0;
        let touched = false;
        if (index >= range.start.row && index <= range.end.row) {
            for (const { element: cell, reference, address } of resolveXlsxCells(row, index, ns)) {
                if (address !== range.startCell && cellInsideRange(reference.row, reference.column, range)) {
                    touched = true;
                    clearCoveredCell(cell, ns);
                    // Explicit s="0" overrides any inherited row/column style.
                    if (getOoxmlAttribute(cell, undefined, 's') === undefined && xlsxCellHasNoSemanticContent(cell)) {
                        row.children.splice(row.children.indexOf(cell), 1);
                        continue;
                    }
                }
                if (reference.column !== priorColumn + 1 && getOoxmlAttribute(cell, undefined, 'r') === undefined)
                    setOoxmlAttribute(cell, ooxmlName('', 'r', ''), address);
                priorColumn = reference.column;
            }
        }
        if (touched && xlsxRowHasNoSemanticContent(row) && getOoxmlAttribute(row, undefined, 's') === undefined) {
            sheetData.children.splice(sheetData.children.indexOf(row), 1);
            continue;
        }
        if (index !== priorRow + 1 && getOoxmlAttribute(row, undefined, 'r') === undefined)
            setOoxmlAttribute(row, ooxmlName('', 'r', ''), String(index));
        priorRow = index;
    }
    if (nativeMetadata) writeXlsxPlannedMetadata(entries, sheetData, context.inspection.profile.spreadsheetml, nativeMetadata);
    else applyMergeMetadata(entries, worksheet, sheetData, range, context.inspection.profile.spreadsheetml);
    const mergeCells = ensureWorksheetChild(worksheet.root, context.inspection.profile.spreadsheetml, 'mergeCells');
    mergeCells.children.push(ooxmlElement(ooxmlName(mergeCells.name.prefix, 'mergeCell', context.inspection.profile.spreadsheetml), [{ name: ooxmlName('', 'ref', ''), value: range.reference }]));
    sortMergeCells(mergeCells, context.inspection.profile.spreadsheetml);
    setOoxmlAttribute(mergeCells, ooxmlName('', 'count', ''), String(childOoxmlElements(mergeCells, context.inspection.profile.spreadsheetml, 'mergeCell').length));
    updateXlsxWorksheetDimension(worksheet.root, sheetData, context.inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, context.sheet.partPath, worksheet.document);
    if (!nativeMetadata) compactMetadata(entries);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
export function applyXlsxUnmergeCellsEdit(entries: Map<string, Uint8Array>, edit: XlsxUnmergeCellsEdit, nativeMetadata?: MetadataPlan): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveEditContext(entries, edit.sheetId);
    const range = validateMergedRange(edit.range);
    if (!context.model.mergedRanges.some(({ reference }) => reference === range.reference)) {
        throw new Error(`XLSX merged-cell range does not exist: ${range.reference}`);
    }
    const worksheet = openWorksheet(entries, context.sheet.partPath, context.inspection.profile.spreadsheetml);
    const sheetData = requiredSheetData(worksheet.root, context.inspection.profile.spreadsheetml, context.sheet.partPath);
    if (nativeMetadata) writeXlsxPlannedMetadata(entries, sheetData, context.inspection.profile.spreadsheetml, nativeMetadata);
    else applySplitMetadata(entries, worksheet, sheetData, range, context.inspection.profile.spreadsheetml);
    const mergeCells = firstOoxmlElement(worksheet.root, context.inspection.profile.spreadsheetml, 'mergeCells');
    if (!mergeCells) throw new Error('Missing XLSX mergeCells');
    const target = childOoxmlElements(mergeCells, context.inspection.profile.spreadsheetml, 'mergeCell')
        .find((element) => parseXlsxCellRangeReference(getOoxmlAttribute(element, undefined, 'ref') ?? '').reference === range.reference);
    if (!target) throw new Error('Missing XLSX mergeCells entry');
    mergeCells.children.splice(mergeCells.children.indexOf(target), 1);
    const remaining = childOoxmlElements(mergeCells, context.inspection.profile.spreadsheetml, 'mergeCell');
    if (remaining.length === 0)
        worksheet.root.children.splice(worksheet.root.children.indexOf(mergeCells), 1);
    else
        setOoxmlAttribute(mergeCells, ooxmlName('', 'count', ''), String(remaining.length));
    updateXlsxWorksheetDimension(worksheet.root, sheetData, context.inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, context.sheet.partPath, worksheet.document);
    if (!nativeMetadata) compactMetadata(entries);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function resolveEditContext(entries: Map<string, Uint8Array>, sheetId: string) {
    if (!sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose merged cells: ${sheet.name}`);
    const model = parseXlsxWorksheetModel(entries, sheetId);
    return { inspection, sheet, model };
}
export function validateMergedRange(raw: string): XlsxCellRangeReference {
    const range = parseXlsxCellRangeReference(raw);
    const size = (range.end.row - range.start.row + 1) * (range.end.column - range.start.column + 1);
    if (size < 2)
        throw new Error(`XLSX merged-cell range must contain at least two cells: ${range.reference}`);
    if (size > MAX_MERGED_RANGE_CELLS) {
        throw new RangeError(`XLSX merged-cell range exceeds ${MAX_MERGED_RANGE_CELLS} cells: ${range.reference}`);
    }
    return range;
}
export function describeXlsxMergeRange<T extends Pick<XlsxWorksheetCellModel,
    'reference'|'row'|'column'|'formula'|'formulaMembership'|'content'|'metadata'>>(model: {
    mergedRanges: readonly {reference:string}[];
    tables?: readonly {range:string;name?:string}[];
    cells: readonly T[];
}, reference: string) {
    const range = validateMergedRange(reference);
    const overlap = model.mergedRanges.find((candidate) => rangesOverlap(parseXlsxCellRangeReference(candidate.reference), range));
    if (overlap) throw new Error(`XLSX merged-cell range overlaps ${overlap.reference}: ${range.reference}`);
    const table = model.tables?.find((candidate) => rangesOverlap(parseXlsxCellRangeReference(candidate.range), range));
    if (table) throw new Error(`XLSX merged-cell range overlaps table ${table.name} (${table.range}): ${range.reference}`);
    const grouped = model.cells.find((cell) => {
        const formula = cell.formula;
        const inside = cellInsideRange(cell.row, cell.column, range);
        if (cell.formulaMembership !== undefined && inside) return true;
        return formula && formula.kind !== 'normal' && (inside || formula.range && rangesOverlap(formula.range, range));
    });
    if (grouped) {
        throw new Error(`XLSX merged-cell edit would corrupt a formula group at ${grouped.reference}`);
    }
    const covered = model.cells.filter((cell) => cell.reference !== range.startCell && cellInsideRange(cell.row, cell.column, range));
    const destructive = covered.filter((cell) => cell.content !== undefined || cell.formula !== undefined || cell.metadata?.richValue);
    return { range, covered, destructive };
}
function clearCoveredCell(cell: OoxmlXmlElement, namespaceUri: string): void {
    for (const child of [...childOoxmlElements(cell)]) {
        if (child.name.namespaceUri === namespaceUri && ['f', 'v', 'is'].includes(child.name.localName)) {
            cell.children.splice(cell.children.indexOf(child), 1);
        }
    }
    setOoxmlAttribute(cell, ooxmlName('', 't', ''), undefined);
    setOoxmlAttribute(cell, ooxmlName('', 'cm', ''), undefined);
    setOoxmlAttribute(cell, ooxmlName('', 'vm', ''), undefined);
}
function applyMergeMetadata(entries: Map<string, Uint8Array>, worksheet: OpenWorksheet, sheetData: OoxmlXmlElement, range: XlsxCellRangeReference, namespaceUri: string): void {
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata)
        return;
    const topLeft = findCell(sheetData, namespaceUri, range.startCell);
    if (!topLeft)
        return;
    const opened = openMetadata(entries, metadata, namespaceUri);
    filterMetadataAttribute(topLeft, 'cm', 'cellMetadata', metadata.cellMetadata, opened.root, ({ type }) => type.behaviors.merge);
    filterMetadataAttribute(topLeft, 'vm', 'valueMetadata', metadata.valueMetadata, opened.root, ({ type }) => type.behaviors.merge);
    writeXlsxPartTree(entries, metadata.partPath, opened.document);
}
function applySplitMetadata(entries: Map<string, Uint8Array>, worksheet: OpenWorksheet, sheetData: OoxmlXmlElement, range: XlsxCellRangeReference, namespaceUri: string): void {
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata)
        return;
    const topLeft = findCell(sheetData, namespaceUri, range.startCell);
    if (!topLeft)
        return;
    const opened = openMetadata(entries, metadata, namespaceUri);
    for (const [attribute, container, blocks] of [
        ['cm', 'cellMetadata', metadata.cellMetadata],
        ['vm', 'valueMetadata', metadata.valueMetadata],
    ] as const) {
        const source = recordsForCell(topLeft, attribute, container, blocks);
        const first = source.filter(({ type }) => type.behaviors.splitFirst || type.behaviors.splitAll);
        setMetadataAttribute(topLeft, attribute, container, blocks, opened.root, first);
        const all = source.filter(({ type }) => type.behaviors.splitAll);
        if (all.length === 0)
            continue;
        forEachRangeCell(range, (rowIndex, column, address) => {
            if (address === range.startCell)
                return;
            const row = ensureXlsxRow(sheetData, namespaceUri, rowIndex);
            const cell = ensureXlsxCell(row, namespaceUri, { row: rowIndex, column });
            const existing = recordsForCell(cell, attribute, container, blocks);
            const incomingTypes = new Set(all.map(({ typeIndex }) => typeIndex));
            setMetadataAttribute(cell, attribute, container, blocks, opened.root, [
                ...existing.filter(({ typeIndex }) => !incomingTypes.has(typeIndex)),
                ...all,
            ]);
        });
    }
    writeXlsxPartTree(entries, metadata.partPath, opened.document);
}
function filterMetadataAttribute(cell: OoxmlXmlElement, attribute: 'cm' | 'vm', container: 'cellMetadata' | 'valueMetadata', blocks: readonly XlsxMetadataBlockModel[], root: OoxmlXmlElement, predicate: (record: MetadataRecord) => boolean): void {
    setMetadataAttribute(cell, attribute, container, blocks, root, recordsForCell(cell, attribute, container, blocks).filter(predicate));
}
function recordsForCell(cell: OoxmlXmlElement, attribute: 'cm' | 'vm', container: 'cellMetadata' | 'valueMetadata', blocks: readonly XlsxMetadataBlockModel[]): XlsxMetadataBlockModel['records'] {
    const raw = getOoxmlAttribute(cell, undefined, attribute);
    if (raw === undefined)
        return Object.freeze([]);
    const block = xlsxMetadataBlock(blocks, Number(raw));
    if (!block)
        throw new Error(`XLSX ${container} index is out of range: ${raw}`);
    return block.records;
}
function setMetadataAttribute(cell: OoxmlXmlElement, attribute: 'cm' | 'vm', container: 'cellMetadata' | 'valueMetadata', blocks: readonly XlsxMetadataBlockModel[], root: OoxmlXmlElement, records: XlsxMetadataBlockModel['records']): void {
    setOoxmlAttribute(cell, ooxmlName('', attribute, ''), records.length === 0
        ? undefined
        : String(internXlsxMetadataBlock(root, container, blocks, records)));
}
function compactMetadata(entries: Map<string, Uint8Array>): void {
    compactXlsxCellMetadata(entries);
    const metadata = parseXlsxMetadataModel(entries);
    if (metadata)
        compactXlsxValueMetadata(entries, metadata);
}
function openWorksheet(entries: Map<string, Uint8Array>, partPath: string, namespaceUri: string): OpenWorksheet {
    const document = readXlsxPartTree(entries, partPath);
    return { document, root: requiredRoot(document, namespaceUri, 'worksheet', partPath) };
}
function openMetadata(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel, namespaceUri: string): OpenWorksheet {
    const document = readXlsxPartTree(entries, metadata.partPath);
    return { document, root: requiredRoot(document, namespaceUri, 'metadata', metadata.partPath) };
}
function requiredRoot(document: OoxmlXmlDocument, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
function requiredSheetData(root: OoxmlXmlElement, namespaceUri: string, partPath: string): OoxmlXmlElement {
    const sheetData = selectedSheetData(root, namespaceUri);
    if (!sheetData)
        throw new Error(`XLSX worksheet sheetData is missing: ${partPath}`);
    return sheetData;
}
function ensureWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, localName: 'mergeCells'): OoxmlXmlElement {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
        return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const order = requireWorksheetChildOrder(localName);
    const insertion = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion >= 0 ? insertion : root.children.length, 0, element);
    return element;
}
function sortMergeCells(container: OoxmlXmlElement, namespaceUri: string): void {
    const elements = childOoxmlElements(container, namespaceUri, 'mergeCell');
    const sorted = [...elements].sort((left, right) => {
        const a = parseXlsxCellRangeReference(getOoxmlAttribute(left, undefined, 'ref') ?? '');
        const b = parseXlsxCellRangeReference(getOoxmlAttribute(right, undefined, 'ref') ?? '');
        return a.start.row - b.start.row || a.start.column - b.start.column
            || a.end.row - b.end.row || a.end.column - b.end.column;
    });
    if (elements.every((element, index) => element === sorted[index]))
        return;
    for (const element of elements)
        container.children.splice(container.children.indexOf(element), 1);
    container.children.push(...sorted);
}
function findCell(sheetData: OoxmlXmlElement, namespaceUri: string, address: string): OoxmlXmlElement | undefined {
    for (const { element: row, index } of resolveXlsxRows(sheetData, namespaceUri)) {
        const found = resolveXlsxCells(row, index, namespaceUri).find((cell) => cell.address === address);
        if (found)
            return found.element;
    }
    return undefined;
}
function forEachRangeCell(range: XlsxCellRangeReference, callback: (row: number, column: number, address: string) => void): void {
    for (let row = range.start.row; row <= range.end.row; row += 1) {
        for (let column = range.start.column; column <= range.end.column; column += 1) {
            callback(row, column, formatXlsxCellReference({ row, column }));
        }
    }
}
function cellInsideRange(row: number, column: number, range: XlsxCellRangeReference): boolean {
    return row >= range.start.row && row <= range.end.row
        && column >= range.start.column && column <= range.end.column;
}
function rangesOverlap(left: XlsxCellRangeReference, right: XlsxCellRangeReference): boolean {
    return left.start.column <= right.end.column && left.end.column >= right.start.column
        && left.start.row <= right.end.row && left.end.row >= right.start.row;
}
