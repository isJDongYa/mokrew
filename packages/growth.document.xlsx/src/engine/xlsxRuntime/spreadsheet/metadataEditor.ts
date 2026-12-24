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
  FormulaValueCategory, XlsxCellContentModel, XlsxFormulaMetadataAssignmentEdit, XlsxMetadataBehaviors,
  XlsxMetadataBlockModel, XlsxMetadataCellOperation, XlsxMetadataModel, XlsxMetadataPasteOperation,
  XlsxMetadataTypeModel, XlsxTypedCellContentEdit,
} from './spreadsheetTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, xlsxXmlPartReader } from '../opc/partTrees.js';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxMetadataModel, xlsxMetadataBlock, xlsxWorksheetMetadataIndexBase, } from './metadata.js';
import { inspectXlsxPackage } from './package.js';
import { compactXlsxValueMetadata } from './richValueEditor.js';
import { parseXlsxDirectFormulaReference } from './formulaReferences.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { parseXlsxCellReference } from './cellReference.js';
import { writeXlsxTypedCellContent, } from './cellContent.js';
import { selectedSheetData, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
const METADATA_PASTE_BEHAVIOR = Object.freeze({
    all: 'pasteAll',
    formulas: 'pasteFormulas',
    values: 'pasteValues',
    formats: 'pasteFormats',
    comments: 'pasteComments',
    dataValidation: 'pasteDataValidation',
    borders: 'pasteBorders',
    columnWidths: 'pasteColumnWidths',
    numberFormats: 'pasteNumberFormats',
});

export function preserveXlsxMetadataIndexDialect(entries: Map<string, Uint8Array>, originalBase: number|undefined) {
    if (originalBase !== 0) return;
    const { profile, parts } = inspectXlsxPackage(entries);
    if (!parts.metadata || profile.conformance === 'strict'
        || xlsxWorksheetMetadataIndexBase(entries, { profile, parts }) === originalBase) return;
    // Once the last index zero is removed, a Transitional file is read as one-based.
    for (const sheet of parts.sheets) {
        if (sheet.kind !== 'worksheet') continue;
        if (!(entries as import('../opc/partTrees.js').PartArchive)[xlsxXmlPartReader]?.(sheet.partPath) && !/\b[cv]m\s*=/u.test(readArchiveText(entries, sheet.partPath))) continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = requiredRoot(document, profile.spreadsheetml, 'worksheet', sheet.partPath);
        const data = selectedSheetData(root, profile.spreadsheetml);
        if (!data) continue;
        let changed = false;
        for (const row of childOoxmlElements(data, profile.spreadsheetml, 'row')) {
            for (const cell of childOoxmlElements(row, profile.spreadsheetml, 'c')) {
                for (const attribute of ['cm', 'vm']) {
                    const value = getOoxmlAttribute(cell, undefined, attribute);
                    if (value === undefined) continue;
                    setOoxmlAttribute(cell, ooxmlName('', attribute, ''), String(Number(value) + 1));
                    changed = true;
                }
            }
        }
        if (changed) writeXlsxPartTree(entries, sheet.partPath, document);
    }
}

/** Propagates fAssign value metadata for a direct-reference formula and enforces fCanCoerce. */
export function applyXlsxFormulaMetadataAssignment(entries: Map<string, Uint8Array>, edit: XlsxFormulaMetadataAssignmentEdit): readonly string[] {
    if (edit.formula.kind !== 'normal')
        return Object.freeze([]);
    const reference = parseXlsxDirectFormulaReference(edit.formula.text);
    if (!reference)
        return Object.freeze([]);
    const before = snapshotXlsxPartState(entries);
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata)
        return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const destinationSheet = workbook.sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!destinationSheet || destinationSheet.kind !== 'worksheet')
        return Object.freeze([]);
    const sourceSheet = reference.sheetName === undefined
        ? destinationSheet
        : workbook.sheets.find(({ name }) => name.toLocaleLowerCase('und') === reference.sheetName?.toLocaleLowerCase('und'));
    if (!sourceSheet || sourceSheet.kind !== 'worksheet')
        return Object.freeze([]);
    if (sourceSheet.id === destinationSheet.id && reference.cell === edit.cell)
        return Object.freeze([]);
    const sourceCell = parseXlsxWorksheetModel(entries, sourceSheet.id).cells
        .find(({ reference: address }) => address === reference.cell);
    if (sourceCell?.valueMetadataIndex === undefined)
        return Object.freeze([]);
    const sourceBlock = xlsxMetadataBlock(metadata.valueMetadata, sourceCell.valueMetadataIndex);
    if (!sourceBlock)
        throw new Error(`XLSX valueMetadata index is out of range: ${sourceCell.valueMetadataIndex}`);
    const assigned = sourceBlock.records.filter(({ type }: { type: XlsxMetadataTypeModel }) => type.behaviors.assign);
    if (assigned.length === 0)
        return Object.freeze([]);
    const coerced = contentCategory(sourceCell.content) !== editContentCategory(edit.content);
    const records = assigned.filter(({ type }: { type: XlsxMetadataTypeModel }) => !coerced || type.behaviors.coerce);
    const coercionError = coerced && assigned.some(({ type }: { type: XlsxMetadataTypeModel }) => !type.behaviors.coerce);
    const metadataDocument = readXlsxPartTree(entries, metadata.partPath);
    const metadataRoot = requiredRoot(metadataDocument, inspection.profile.spreadsheetml, 'metadata', metadata.partPath);
    const worksheetDocument = readXlsxPartTree(entries, destinationSheet.partPath);
    const worksheetRoot = requiredRoot(worksheetDocument, inspection.profile.spreadsheetml, 'worksheet', destinationSheet.partPath);
    const sheetData = selectedSheetData(worksheetRoot, inspection.profile.spreadsheetml);
    if (!sheetData)
        throw new Error(`XLSX worksheet sheetData is missing: ${destinationSheet.partPath}`);
    const destinationReference = parseXlsxCellReference(edit.cell);
    const row = ensureXlsxRow(sheetData, inspection.profile.spreadsheetml, destinationReference.row);
    const cell = ensureXlsxCell(row, inspection.profile.spreadsheetml, destinationReference);
    const destinationRaw = getOoxmlAttribute(cell, undefined, 'vm');
    const destinationRecords = destinationRaw === undefined
        ? []
        : xlsxMetadataBlock(metadata.valueMetadata, Number(destinationRaw))?.records;
    if (destinationRaw !== undefined && !destinationRecords) {
        throw new Error(`XLSX valueMetadata index is out of range: ${destinationRaw}`);
    }
    const incomingTypes = new Set(records.map(({ typeIndex }) => typeIndex));
    const merged = [
        ...(destinationRecords ?? []).filter(({ typeIndex }) => !incomingTypes.has(typeIndex)),
        ...records,
    ];
    setOoxmlAttribute(cell, ooxmlName('', 'vm', ''), merged.length === 0 ? undefined : String(internXlsxMetadataBlock(metadataRoot, 'valueMetadata', metadata.valueMetadata, merged)));
    if (coercionError)
        writeXlsxTypedCellContent(cell, inspection.profile.spreadsheetml, { kind: 'error', code: '#VALUE!' }, edit.formula, workbook.properties.dateSystem, edit.cell);
    updateXlsxWorksheetDimension(worksheetRoot, sheetData, inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, metadata.partPath, metadataDocument);
    writeXlsxPartTree(entries, destinationSheet.partPath, worksheetDocument);
    compactXlsxCellMetadata(entries);
    const updated = parseXlsxMetadataModel(entries);
    if (updated)
        compactXlsxValueMetadata(entries, updated);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function contentCategory(content: XlsxCellContentModel | undefined): FormulaValueCategory {
    if (!content)
        return 'blank';
    if (content.kind === 'number' || content.kind === 'date')
        return 'number';
    if (content.kind === 'boolean')
        return 'boolean';
    if (content.kind === 'error')
        return 'error';
    return 'string';
}
function editContentCategory(content: XlsxTypedCellContentEdit): FormulaValueCategory {
    if (content.kind === 'blank')
        return 'blank';
    if (content.kind === 'number' || content.kind === 'date' || content.kind === 'serialDateTime'
        || content.kind === 'time' || content.kind === 'duration')
        return 'number';
    if (content.kind === 'boolean')
        return 'boolean';
    if (content.kind === 'error')
        return 'error';
    return 'string';
}
/** Applies ISO metadataType survival flags after a content edit, then compacts orphaned blocks. */
export function applyXlsxMetadataCellOperation(entries: Map<string, Uint8Array>, worksheetPart: string, cells: readonly string[], operation: XlsxMetadataCellOperation, attributes: readonly ('cm' | 'vm')[] = ['cm', 'vm']): readonly string[] {
    if (cells.length === 0)
        return Object.freeze([]);
    const before = snapshotXlsxPartState(entries);
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata)
        return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const worksheetDocument = readXlsxPartTree(entries, worksheetPart);
    const worksheetRoot = requiredRoot(worksheetDocument, inspection.profile.spreadsheetml, 'worksheet', worksheetPart);
    const sheetData = selectedSheetData(worksheetRoot, inspection.profile.spreadsheetml);
    if (!sheetData)
        return Object.freeze([]);
    const targetCells = new Set(cells);
    const filteredAttributes = new Set(attributes);
    const metadataDocument = readXlsxPartTree(entries, metadata.partPath);
    const metadataRoot = requiredRoot(metadataDocument, inspection.profile.spreadsheetml, 'metadata', metadata.partPath);
    let metadataChanged = false;
    for (const { element: row, index: rowIndex } of resolveXlsxRows(sheetData, inspection.profile.spreadsheetml)) {
        for (const { element: cell, address } of resolveXlsxCells(row, rowIndex, inspection.profile.spreadsheetml)) {
            if (!targetCells.has(address))
                continue;
            if (filteredAttributes.has('cm')) {
                metadataChanged = filterCellMetadataAttribute(cell, 'cm', metadata.cellMetadata, metadataRoot, 'cellMetadata', operation) || metadataChanged;
            }
            if (filteredAttributes.has('vm')) {
                metadataChanged = filterCellMetadataAttribute(cell, 'vm', metadata.valueMetadata, metadataRoot, 'valueMetadata', operation) || metadataChanged;
            }
            if (xlsxCellHasNoSemanticContent(cell))
                row.children.splice(row.children.indexOf(cell), 1);
        }
        if (xlsxRowHasNoSemanticContent(row))
            sheetData.children.splice(sheetData.children.indexOf(row), 1);
    }
    updateXlsxWorksheetDimension(worksheetRoot, sheetData, inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, worksheetPart, worksheetDocument);
    if (metadataChanged) {
        writeXlsxPartTree(entries, metadata.partPath, metadataDocument);
    }
    if (metadataChanged) {
        compactXlsxCellMetadata(entries);
        const updated = parseXlsxMetadataModel(entries);
        if (updated)
            compactXlsxValueMetadata(entries, updated);
    }
    return Object.freeze(diffXlsxPartState(before, entries));
}
function filterCellMetadataAttribute(cell: OoxmlXmlElement, attributeName: 'cm' | 'vm', blocks: readonly XlsxMetadataBlockModel[], metadataRoot: OoxmlXmlElement, containerName: 'cellMetadata' | 'valueMetadata', operation: XlsxMetadataCellOperation): boolean {
    const raw = getOoxmlAttribute(cell, undefined, attributeName);
    if (raw === undefined)
        return false;
    const oldIndex = Number(raw);
    const block = xlsxMetadataBlock(blocks, oldIndex);
    if (!block)
        throw new Error(`XLSX ${containerName} index is out of range: ${raw}`);
    const retained = block.records.filter(({ type }: { type: XlsxMetadataTypeModel }) => metadataSurvives(type.behaviors, operation));
    if (retained.length === block.records.length)
        return false;
    if (retained.length === 0) {
        setOoxmlAttribute(cell, ooxmlName('', attributeName, ''), undefined);
        return true;
    }
    const index = internXlsxMetadataBlock(metadataRoot, containerName, blocks, retained);
    setOoxmlAttribute(cell, ooxmlName('', attributeName, ''), String(index));
    return true;
}
function metadataSurvives(behaviors: XlsxMetadataBehaviors, operation: XlsxMetadataCellOperation): boolean {
    return behaviors[operation];
}
/**
 * Applies ISO/IEC 29500 metadataType copy/paste flags to a copied cell. Metadata
 * whose paste flag is false remains attached to the destination; copied records
 * whose copy and matching paste flags are true replace records of the same type.
 */
export function copyXlsxCellMetadataAttributes(source: OoxmlXmlElement | undefined, destinationBefore: OoxmlXmlElement | undefined, destinationAfter: OoxmlXmlElement, metadata: XlsxMetadataModel, metadataRoot: OoxmlXmlElement, operation: XlsxMetadataPasteOperation): boolean {
    const behavior = METADATA_PASTE_BEHAVIOR[operation==='validation'?'dataValidation':operation];
    let changed = false;
    changed = copyMetadataAttribute(source, destinationBefore, destinationAfter, 'cm', 'cellMetadata', metadata.cellMetadata, metadataRoot, behavior) || changed;
    changed = copyMetadataAttribute(source, destinationBefore, destinationAfter, 'vm', 'valueMetadata', metadata.valueMetadata, metadataRoot, behavior) || changed;
    return changed;
}
function copyMetadataAttribute(source: OoxmlXmlElement | undefined, destinationBefore: OoxmlXmlElement | undefined, destinationAfter: OoxmlXmlElement, attributeName: 'cm' | 'vm', containerName: 'cellMetadata' | 'valueMetadata', blocks: readonly XlsxMetadataBlockModel[], metadataRoot: OoxmlXmlElement, behavior: keyof XlsxMetadataBehaviors): boolean {
    const sourceRecords = metadataRecords(source, attributeName, containerName, blocks)
        .filter(({ type }) => type.behaviors.copy && type.behaviors[behavior]);
    const destinationRecords = metadataRecords(destinationBefore, attributeName, containerName, blocks)
        .filter(({ type }) => !type.behaviors[behavior]);
    const incomingTypes = new Set(sourceRecords.map(({ typeIndex }) => typeIndex));
    const records = [
        ...destinationRecords.filter(({ typeIndex }) => !incomingTypes.has(typeIndex)),
        ...sourceRecords,
    ];
    const oldValue = getOoxmlAttribute(destinationAfter, undefined, attributeName);
    const newValue = records.length === 0
        ? undefined
        : String(internXlsxMetadataBlock(metadataRoot, containerName, blocks, records));
    if (oldValue === newValue)
        return false;
    setOoxmlAttribute(destinationAfter, ooxmlName('', attributeName, ''), newValue);
    return true;
}
function metadataRecords(cell: OoxmlXmlElement | undefined, attributeName: 'cm' | 'vm', containerName: 'cellMetadata' | 'valueMetadata', blocks: readonly XlsxMetadataBlockModel[]): XlsxMetadataBlockModel['records'] {
    if (!cell)
        return Object.freeze([]);
    const raw = getOoxmlAttribute(cell, undefined, attributeName);
    if (raw === undefined)
        return Object.freeze([]);
    const block = xlsxMetadataBlock(blocks, Number(raw));
    if (!block)
        throw new Error(`XLSX ${containerName} index is out of range: ${raw}`);
    return block.records;
}
export function internXlsxMetadataBlock(root: OoxmlXmlElement, containerName: 'cellMetadata' | 'valueMetadata', originalBlocks: readonly XlsxMetadataBlockModel[], records: XlsxMetadataBlockModel['records'], indexBase = originalBlocks[0]?.blockIndex ?? 1): number {
    const existing = originalBlocks.find((block) => sameRecords(block.records, records));
    if (existing)
        return existing.blockIndex;
    let container = firstOoxmlElement(root, root.name.namespaceUri, containerName);
    if (!container) {
        container = ooxmlElement(ooxmlName(root.name.prefix, containerName, root.name.namespaceUri));
        const next = root.children.findIndex(node => node.kind === 'element' && node.name.namespaceUri === root.name.namespaceUri
            && (node.name.localName === 'extLst' || containerName === 'cellMetadata' && node.name.localName === 'valueMetadata'));
        root.children.splice(next < 0 ? root.children.length : next, 0, container);
    }
    const blocks = childOoxmlElements(container, root.name.namespaceUri, 'bk');
    const duplicate = blocks.findIndex((candidate) => {
        const candidates = childOoxmlElements(candidate, root.name.namespaceUri, 'rc');
        return candidates.length === records.length && candidates.every((record, index) => getOoxmlAttribute(record, undefined, 't') === String(itemAt(records, index).typeIndex)
            && getOoxmlAttribute(record, undefined, 'v') === String(itemAt(records, index).valueIndex));
    });
    if (duplicate >= 0)
        return duplicate + indexBase;
    container.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'bk', root.name.namespaceUri), [], records.map((record) => ooxmlElement(ooxmlName(root.name.prefix, 'rc', root.name.namespaceUri), [
        { name: ooxmlName('', 't', ''), value: String(record.typeIndex) },
        { name: ooxmlName('', 'v', ''), value: String(record.valueIndex) },
    ]))));
    setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(blocks.length + 1));
    return blocks.length + indexBase;
}
/** Writes the block numbers and cell bindings already chosen by the workbook AST. */
export type MetadataPlan = {additions:readonly [];patches:readonly []} | {
    partPath:string;
    indexBase:number;
    additions:readonly {kind:'cellMetadata'|'valueMetadata';blockIndex:number;records:XlsxMetadataBlockModel['records']}[];
    patches:readonly {ref:string;cm?:number;vm?:number}[];
};
export function writeXlsxCacheBindings(entries: Map<string, Uint8Array>, {partPath,metadataPlan}: {kind?:string;partPath?:string;metadataPlan?:MetadataPlan}) {
    if(!partPath || !metadataPlan)throw new Error('Missing XLSX metadata cache binding');
    const document=readXlsxPartTree(entries,partPath);
    const root=document.children.find(node=>node.kind==='element');
    if (!root) throw new Error('Missing XLSX metadata root');
    const ns=root.name.namespaceUri;
    const sheetData=selectedSheetData(root, ns);
    if (!sheetData) throw new Error('XLSX worksheet sheetData is missing');
    writeXlsxPlannedMetadata(entries,sheetData,ns,metadataPlan);
    writeXlsxPartTree(entries,partPath,document);
}
export function writeXlsxPlannedMetadata(entries: Map<string, Uint8Array>, sheetData: OoxmlXmlElement, namespaceUri: string, plan: MetadataPlan) {
    if ('partPath' in plan && plan.additions.length) {
        const document = readXlsxPartTree(entries, plan.partPath);
        const root = requiredRoot(document, namespaceUri, 'metadata', plan.partPath);
        for (const { kind, blockIndex, records } of plan.additions) {
            const written = internXlsxMetadataBlock(root, kind, [], records, plan.indexBase);
            if (written !== blockIndex) throw new Error('XLSX metadata write sequence is out of sync with the native workbook');
        }
        writeXlsxPartTree(entries, plan.partPath, document);
    }
    const rows = new Map(resolveXlsxRows(sheetData, namespaceUri).map(({ element, index }) => [index, element]));
    for (const { ref, cm, vm } of plan.patches) {
        const reference = parseXlsxCellReference(ref);
        const row = rows.get(reference.row) ?? (cm === undefined && vm === undefined ? undefined
            : ensureXlsxRow(sheetData, namespaceUri, reference.row));
        if (!row) continue;
        rows.set(reference.row, row);
        const cell = cm === undefined && vm === undefined
            ? resolveXlsxCells(row, reference.row, namespaceUri).find(({ address }) => address === ref)?.element
            : ensureXlsxCell(row, namespaceUri, reference);
        if (!cell) continue;
        setOoxmlAttribute(cell, ooxmlName('', 'cm', ''), cm === undefined ? undefined : String(cm));
        setOoxmlAttribute(cell, ooxmlName('', 'vm', ''), vm === undefined ? undefined : String(vm));
        if (xlsxCellHasNoSemanticContent(cell)) row.children.splice(row.children.indexOf(cell), 1);
    }
}

function sameRecords(left: XlsxMetadataBlockModel['records'], right: XlsxMetadataBlockModel['records']): boolean {
    return left.length === right.length && left.every((record, index) => record.typeIndex === itemAt(right, index).typeIndex && record.valueIndex === itemAt(right, index).valueIndex);
}
export function compactXlsxCellMetadata(entries: Map<string, Uint8Array>): void {
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata || metadata.cellMetadata.length === 0)
        return;
    const inspection = inspectXlsxPackage(entries);
    const usage = metadataIndexUsage(entries, 'cm', inspection.profile.spreadsheetml);
    const document = readXlsxPartTree(entries, metadata.partPath);
    const root = requiredRoot(document, inspection.profile.spreadsheetml, 'metadata', metadata.partPath);
    const container = firstOoxmlElement(root, root.name.namespaceUri, 'cellMetadata');
    if (!container)
        return;
    const blocks = childOoxmlElements(container, root.name.namespaceUri, 'bk');
    const mapping = new Map<number, number>();
    const indexBase = metadata.indexBase ?? 1;
    let next = indexBase;
    for (const [index, block] of blocks.entries()) {
        const previous = index + indexBase;
        if (!usage.has(previous))
            container.children.splice(container.children.indexOf(block), 1);
        else
            mapping.set(previous, next++);
    }
    // CT_MetadataBlocks requires at least one bk when the optional container is present.
    if (!mapping.size && childOoxmlElements(container).length===0) root.children.splice(root.children.indexOf(container),1);
    else setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(mapping.size));
    writeXlsxPartTree(entries, metadata.partPath, document);
    rewriteWorksheetMetadataIndexes(entries, 'cm', mapping, inspection.profile.spreadsheetml);
}
function metadataIndexUsage(entries: Map<string, Uint8Array>, attributeName: 'cm' | 'vm', namespaceUri: string): ReadonlySet<number> {
    const usage = new Set<number>();
    for (const sheet of inspectXlsxPackage(entries).parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = requiredRoot(document, namespaceUri, 'worksheet', sheet.partPath);
        const sheetData = selectedSheetData(root, namespaceUri);
        if (!sheetData)
            continue;
        for (const { element: row, index } of resolveXlsxRows(sheetData, namespaceUri)) {
            for (const { element: cell } of resolveXlsxCells(row, index, namespaceUri)) {
                const raw = getOoxmlAttribute(cell, undefined, attributeName);
                if (raw !== undefined)
                    usage.add(Number(raw));
            }
        }
    }
    return usage;
}
function rewriteWorksheetMetadataIndexes(entries: Map<string, Uint8Array>, attributeName: 'cm' | 'vm', mapping: ReadonlyMap<number, number>, namespaceUri: string): void {
    for (const sheet of inspectXlsxPackage(entries).parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = requiredRoot(document, namespaceUri, 'worksheet', sheet.partPath);
        const sheetData = selectedSheetData(root, namespaceUri);
        if (!sheetData)
            continue;
        let changed = false;
        for (const { element: row, index } of resolveXlsxRows(sheetData, namespaceUri)) {
            for (const { element: cell } of resolveXlsxCells(row, index, namespaceUri)) {
                const raw = getOoxmlAttribute(cell, undefined, attributeName);
                if (raw === undefined)
                    continue;
                const next = mapping.get(Number(raw));
                if (next === undefined)
                    throw new Error(`XLSX live ${attributeName} metadata index was removed: ${raw}`);
                if (raw !== String(next)) {
                    setOoxmlAttribute(cell, ooxmlName('', attributeName, ''), String(next));
                    changed = true;
                }
            }
        }
        if (changed)
            writeXlsxPartTree(entries, sheet.partPath, document);
    }
}
function requiredRoot(document: OoxmlXmlDocument, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
