// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/metadataEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxMetadataModel, xlsxMetadataBlock, xlsxWorksheetMetadataIndexBase, } from './metadata.js';
import { inspectXlsxPackage } from './package.js';
import { compactXlsxValueMetadata } from './richValueEditor.js';
import { parseXlsxDirectFormulaReference } from './formulaReferences.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { parseXlsxCellReference } from './cellReference.js';
import { writeXlsxTypedCellContent, } from './cellContent.js';
import { ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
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

export function preserveXlsxMetadataIndexDialect(entries, originalBase) {
    if (originalBase !== 0) return;
    const { profile, parts } = inspectXlsxPackage(entries);
    if (!parts.metadata || profile.conformance === 'strict'
        || xlsxWorksheetMetadataIndexBase(entries, { profile, parts }) === originalBase) return;
    // Once the last index zero is removed, a Transitional file is read as one-based.
    for (const sheet of parts.sheets) {
        if (sheet.kind !== 'worksheet') continue;
        const source = readArchiveText(entries, sheet.partPath);
        if (!/\b[cv]m\s*=/u.test(source)) continue;
        const document = parseOoxmlXml(source, sheet.partPath);
        const root = requiredRoot(document, profile.spreadsheetml, 'worksheet', sheet.partPath);
        const data = firstOoxmlElement(root, profile.spreadsheetml, 'sheetData');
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
        if (changed) writeArchiveText(entries, sheet.partPath, serializeOoxmlXml(document));
    }
}

/** Propagates fAssign value metadata for a direct-reference formula and enforces fCanCoerce. */
export function applyXlsxFormulaMetadataAssignment(entries, edit) {
    if (edit.formula.kind !== 'normal')
        return Object.freeze([]);
    const reference = parseXlsxDirectFormulaReference(edit.formula.text);
    if (!reference)
        return Object.freeze([]);
    const before = new Map(entries);
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata)
        return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const destinationSheet = workbook.sheets.find(({ id }) => id === edit.sheetId);
    if (!destinationSheet || destinationSheet.kind !== 'worksheet')
        return Object.freeze([]);
    const sourceSheet = reference.sheetName === undefined
        ? destinationSheet
        : workbook.sheets.find(({ name }) => name.toLocaleLowerCase('und') === reference.sheetName.toLocaleLowerCase('und'));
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
    const assigned = sourceBlock.records.filter(({ type }) => type.behaviors.assign);
    if (assigned.length === 0)
        return Object.freeze([]);
    const coerced = contentCategory(sourceCell.content) !== editContentCategory(edit.content);
    const records = assigned.filter(({ type }) => !coerced || type.behaviors.coerce);
    const coercionError = coerced && assigned.some(({ type }) => !type.behaviors.coerce);
    const metadataSource = readArchiveText(entries, metadata.partPath);
    const metadataDocument = parseOoxmlXml(metadataSource, metadata.partPath);
    const metadataRoot = requiredRoot(metadataDocument, inspection.profile.spreadsheetml, 'metadata', metadata.partPath);
    const worksheetSource = readArchiveText(entries, destinationSheet.partPath);
    const worksheetDocument = parseOoxmlXml(worksheetSource, destinationSheet.partPath);
    const worksheetRoot = requiredRoot(worksheetDocument, inspection.profile.spreadsheetml, 'worksheet', destinationSheet.partPath);
    const sheetData = firstOoxmlElement(worksheetRoot, inspection.profile.spreadsheetml, 'sheetData');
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
    const metadataSerialized = serializeOoxmlXml(metadataDocument);
    if (metadataSerialized !== metadataSource)
        writeArchiveText(entries, metadata.partPath, metadataSerialized);
    const worksheetSerialized = serializeOoxmlXml(worksheetDocument);
    if (worksheetSerialized !== worksheetSource)
        writeArchiveText(entries, destinationSheet.partPath, worksheetSerialized);
    compactXlsxCellMetadata(entries);
    const updated = parseXlsxMetadataModel(entries);
    if (updated)
        compactXlsxValueMetadata(entries, updated);
    return Object.freeze(changedArchiveParts(before, entries));
}
function contentCategory(content) {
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
function editContentCategory(content) {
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
export function applyXlsxMetadataCellOperation(entries, worksheetPart, cells, operation, attributes = ['cm', 'vm']) {
    if (cells.length === 0)
        return Object.freeze([]);
    const before = new Map(entries);
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata)
        return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const worksheetSource = readArchiveText(entries, worksheetPart);
    const worksheetDocument = parseOoxmlXml(worksheetSource, worksheetPart);
    const worksheetRoot = requiredRoot(worksheetDocument, inspection.profile.spreadsheetml, 'worksheet', worksheetPart);
    const sheetData = firstOoxmlElement(worksheetRoot, inspection.profile.spreadsheetml, 'sheetData');
    if (!sheetData)
        return Object.freeze([]);
    const targetCells = new Set(cells);
    const filteredAttributes = new Set(attributes);
    const metadataSource = readArchiveText(entries, metadata.partPath);
    const metadataDocument = parseOoxmlXml(metadataSource, metadata.partPath);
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
    const worksheetSerialized = serializeOoxmlXml(worksheetDocument);
    if (worksheetSerialized !== worksheetSource)
        writeArchiveText(entries, worksheetPart, worksheetSerialized);
    if (metadataChanged) {
        const metadataSerialized = serializeOoxmlXml(metadataDocument);
        if (metadataSerialized !== metadataSource)
            writeArchiveText(entries, metadata.partPath, metadataSerialized);
    }
    if (metadataChanged) {
        compactXlsxCellMetadata(entries);
        const updated = parseXlsxMetadataModel(entries);
        if (updated)
            compactXlsxValueMetadata(entries, updated);
    }
    return Object.freeze(changedArchiveParts(before, entries));
}
function filterCellMetadataAttribute(cell, attributeName, blocks, metadataRoot, containerName, operation) {
    const raw = getOoxmlAttribute(cell, undefined, attributeName);
    if (raw === undefined)
        return false;
    const oldIndex = Number(raw);
    const block = xlsxMetadataBlock(blocks, oldIndex);
    if (!block)
        throw new Error(`XLSX ${containerName} index is out of range: ${raw}`);
    const retained = block.records.filter(({ type }) => metadataSurvives(type.behaviors, operation));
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
function metadataSurvives(behaviors, operation) {
    return behaviors[operation];
}
/**
 * Applies ISO/IEC 29500 metadataType copy/paste flags to a copied cell. Metadata
 * whose paste flag is false remains attached to the destination; copied records
 * whose copy and matching paste flags are true replace records of the same type.
 */
export function copyXlsxCellMetadataAttributes(source, destinationBefore, destinationAfter, metadata, metadataRoot, operation) {
    const behavior = METADATA_PASTE_BEHAVIOR[operation];
    let changed = false;
    changed = copyMetadataAttribute(source, destinationBefore, destinationAfter, 'cm', 'cellMetadata', metadata.cellMetadata, metadataRoot, behavior) || changed;
    changed = copyMetadataAttribute(source, destinationBefore, destinationAfter, 'vm', 'valueMetadata', metadata.valueMetadata, metadataRoot, behavior) || changed;
    return changed;
}
function copyMetadataAttribute(source, destinationBefore, destinationAfter, attributeName, containerName, blocks, metadataRoot, behavior) {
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
function metadataRecords(cell, attributeName, containerName, blocks) {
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
export function internXlsxMetadataBlock(root, containerName, originalBlocks, records, indexBase = originalBlocks[0]?.blockIndex ?? 1) {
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
        return candidates.length === records.length && candidates.every((record, index) => getOoxmlAttribute(record, undefined, 't') === String(records[index].typeIndex)
            && getOoxmlAttribute(record, undefined, 'v') === String(records[index].valueIndex));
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
export function writeXlsxPlannedMetadata(entries, sheetData, namespaceUri, plan) {
    if (plan.additions.length) {
        const document = parseOoxmlXml(readArchiveText(entries, plan.partPath), plan.partPath);
        const root = requiredRoot(document, namespaceUri, 'metadata', plan.partPath);
        for (const { kind, blockIndex, records } of plan.additions) {
            const written = internXlsxMetadataBlock(root, kind, [], records, plan.indexBase);
            if (written !== blockIndex) throw new Error('XLSX metadata write sequence is out of sync with the native workbook');
        }
        writeArchiveText(entries, plan.partPath, serializeOoxmlXml(document));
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

function sameRecords(left, right) {
    return left.length === right.length && left.every((record, index) => record.typeIndex === right[index].typeIndex && record.valueIndex === right[index].valueIndex);
}
export function compactXlsxCellMetadata(entries) {
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata || metadata.cellMetadata.length === 0)
        return;
    const inspection = inspectXlsxPackage(entries);
    const usage = metadataIndexUsage(entries, 'cm', inspection.profile.spreadsheetml);
    const document = parseOoxmlXml(readArchiveText(entries, metadata.partPath), metadata.partPath);
    const root = requiredRoot(document, inspection.profile.spreadsheetml, 'metadata', metadata.partPath);
    const container = firstOoxmlElement(root, root.name.namespaceUri, 'cellMetadata');
    if (!container)
        return;
    const blocks = childOoxmlElements(container, root.name.namespaceUri, 'bk');
    const mapping = new Map();
    let next = metadata.indexBase;
    for (const [index, block] of blocks.entries()) {
        const previous = index + metadata.indexBase;
        if (!usage.has(previous))
            container.children.splice(container.children.indexOf(block), 1);
        else
            mapping.set(previous, next++);
    }
    setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(mapping.size));
    writeArchiveText(entries, metadata.partPath, serializeOoxmlXml(document));
    rewriteWorksheetMetadataIndexes(entries, 'cm', mapping, inspection.profile.spreadsheetml);
}
function metadataIndexUsage(entries, attributeName, namespaceUri) {
    const usage = new Set();
    for (const sheet of inspectXlsxPackage(entries).parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = parseOoxmlXml(readArchiveText(entries, sheet.partPath), sheet.partPath);
        const root = requiredRoot(document, namespaceUri, 'worksheet', sheet.partPath);
        const sheetData = firstOoxmlElement(root, namespaceUri, 'sheetData');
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
function rewriteWorksheetMetadataIndexes(entries, attributeName, mapping, namespaceUri) {
    for (const sheet of inspectXlsxPackage(entries).parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const source = readArchiveText(entries, sheet.partPath);
        const document = parseOoxmlXml(source, sheet.partPath);
        const root = requiredRoot(document, namespaceUri, 'worksheet', sheet.partPath);
        const sheetData = firstOoxmlElement(root, namespaceUri, 'sheetData');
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
            writeArchiveText(entries, sheet.partPath, serializeOoxmlXml(document));
    }
}
function requiredRoot(document, namespaceUri, localName, partPath) {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || roots[0].name.namespaceUri !== namespaceUri || roots[0].name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return roots[0];
}
function changedArchiveParts(before, after) {
    const paths = new Set([...before.keys(), ...after.keys()]);
    return [...paths].filter((partPath) => !sameBytes(before.get(partPath), after.get(partPath))).sort();
}
function sameBytes(left, right) {
    if (left === right)
        return true;
    if (!left || !right || left.byteLength !== right.byteLength)
        return false;
    for (let index = 0; index < left.byteLength; index += 1)
        if (left[index] !== right[index])
            return false;
    return true;
}
