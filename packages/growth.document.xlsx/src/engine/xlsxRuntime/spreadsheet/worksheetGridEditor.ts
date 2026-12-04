// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/worksheetGridEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference, } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { ensureXlsxCell, ensureXlsxRow, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { validateXlsxTypedCellContent, writeXlsxTypedCellContent, } from './cellContent.js';
import { countXlsxSharedStrings } from './sharedStrings.js';
import { cleanupUnusedXlsxDynamicArrayMetadata, ensureXlsxDynamicArrayMetadata, } from './formulaMetadata.js';
import { applyXlsxFormulaMetadataAssignment, applyXlsxMetadataCellOperation, writeXlsxPlannedMetadata, } from './metadataEditor.js';
import { parseXlsxMetadataModel } from './metadata.js';
export function applyXlsxWorksheetCellPropertiesEdit(entries, edit) {
    validateCellPropertiesEdit(edit);
    if (edit.styleIndex === undefined
        && edit.cellMetadataIndex === undefined
        && edit.valueMetadataIndex === undefined
        && edit.phonetic === undefined)
        return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose editable cells: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const metadata = parseXlsxMetadataModel(entries);
    validateMetadataReference(edit.cellMetadataIndex, metadata?.cellMetadata.length ?? 0, 'cellMetadataIndex');
    validateMetadataReference(edit.valueMetadataIndex, metadata?.valueMetadata.length ?? 0, 'valueMetadataIndex');
    const source = readArchiveText(entries, sheet.partPath);
    const document = parseOoxmlXml(source, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const sheetData = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetData');
    const reference = parseXlsxCellReference(edit.cell);
    const row = ensureXlsxRow(sheetData, inspection.profile.spreadsheetml, reference.row);
    const cell = ensureXlsxCell(row, inspection.profile.spreadsheetml, reference);
    setNullableAttribute(cell, 's', edit.styleIndex);
    setNullableAttribute(cell, 'cm', edit.cellMetadataIndex);
    setNullableAttribute(cell, 'vm', edit.valueMetadataIndex);
    setNullableBoolean(cell, 'ph', edit.phonetic);
    if (xlsxCellHasNoSemanticContent(cell))
        row.children.splice(row.children.indexOf(cell), 1);
    if (xlsxRowHasNoSemanticContent(row))
        sheetData.children.splice(sheetData.children.indexOf(row), 1);
    updateXlsxWorksheetDimension(root, sheetData, inspection.profile.spreadsheetml);
    const serialized = serializeOoxmlXml(document);
    if (serialized === source)
        return Object.freeze([]);
    writeArchiveText(entries, sheet.partPath, serialized);
    return Object.freeze([sheet.partPath]);
}
export function applyXlsxWorksheetTypedCellEdit(entries, edit, nativeMetadata) {
    const before = new Map(entries);
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const reference = parseXlsxCellReference(edit.cell);
    const inspection = inspectXlsxPackage(entries);
    const sharedStringCount = countXlsxSharedStrings(entries, inspection.parts.sharedStrings, inspection.profile.spreadsheetml);
    const workbook = parseXlsxWorkbookModel(entries);
    validateXlsxTypedCellContent(edit.content, edit.formula, sharedStringCount, workbook.properties.dateSystem, edit.cell);
    const sheet = workbook.sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose editable cells: ${sheet.name}`);
    const existingModel = parseXlsxWorksheetModel(entries, edit.sheetId);
    const source = readArchiveText(entries, sheet.partPath);
    const document = parseOoxmlXml(source, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const sheetData = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetData');
    const row = ensureXlsxRow(sheetData, inspection.profile.spreadsheetml, reference.row);
    const cell = ensureXlsxCell(row, inspection.profile.spreadsheetml, reference);
    const existingCell = existingModel.cells.find(({ reference: candidate }) => candidate === edit.cell);
    if (existingCell?.formula?.kind === 'shared' && existingCell.formula.role === 'master') {
        removeSharedFormulaFollowers(sheetData, inspection.profile.spreadsheetml, existingCell.formula.sharedIndex, edit.cell);
    }
    if (edit.formula?.kind === 'dynamicArray') {
        const metadata = ensureXlsxDynamicArrayMetadata(entries, inspection);
        const currentMetadataIndex = getOoxmlAttribute(cell, undefined, 'cm');
        if (currentMetadataIndex !== undefined
            && Number(currentMetadataIndex) !== metadata.cellMetadataIndex
            && existingCell?.formula?.kind !== 'dynamicArray') {
            throw new Error(`XLSX ${edit.cell} already has unrelated cell metadata and cannot be replaced by dynamic-array metadata`);
        }
        setOoxmlAttribute(cell, ooxmlName('', 'cm', ''), String(metadata.cellMetadataIndex));
    }
    else if (existingCell?.formula?.kind === 'dynamicArray') {
        const namespace = inspection.profile.spreadsheetml;
        setOoxmlAttribute(cell, ooxmlName('', 'cm', ''), undefined);
        const released = new Set(existingModel.cells.filter(item => item.formulaMembership?.kind === 'dynamicArray'
            && item.formulaMembership.masterCell === edit.cell).map(item => item.reference));
        for (const spillRow of childOoxmlElements(sheetData, namespace, 'row')) {
            for (const follower of childOoxmlElements(spillRow, namespace, 'c')) {
                const reference = getOoxmlAttribute(follower, undefined, 'r');
                if (!released.has(reference)) continue;
                writeXlsxTypedCellContent(follower, namespace, { kind:'blank' }, undefined, workbook.properties.dateSystem, reference);
                if (xlsxCellHasNoSemanticContent(follower)) spillRow.children.splice(spillRow.children.indexOf(follower),1);
            }
            if (spillRow !== row && xlsxRowHasNoSemanticContent(spillRow)) sheetData.children.splice(sheetData.children.indexOf(spillRow),1);
        }
    }
    writeXlsxTypedCellContent(cell, inspection.profile.spreadsheetml, edit.content, edit.formula, workbook.properties.dateSystem, edit.cell);
    if (edit.formula?.kind === 'shared') {
        synchronizeSharedFormulaFollowers(sheetData, inspection.profile.spreadsheetml, edit.cell, edit.formula.sharedIndex, edit.formula.range);
    }
    if (nativeMetadata) writeXlsxPlannedMetadata(entries, sheetData, inspection.profile.spreadsheetml, nativeMetadata);
    const cellIndex = row.children.indexOf(cell);
    if (cellIndex >= 0 && xlsxCellHasNoSemanticContent(cell))
        row.children.splice(cellIndex, 1);
    if (xlsxRowHasNoSemanticContent(row))
        sheetData.children.splice(sheetData.children.indexOf(row), 1);
    updateXlsxWorksheetDimension(root, sheetData, inspection.profile.spreadsheetml);
    const serialized = serializeOoxmlXml(document);
    if (serialized !== source)
        writeArchiveText(entries, sheet.partPath, serialized);
    if (!nativeMetadata) applyXlsxMetadataCellOperation(entries, sheet.partPath, [edit.cell], edit.content.kind === 'blank' ? 'clearContents' : 'edit', edit.formula?.kind === 'dynamicArray' ? ['vm'] : ['cm', 'vm']);
    if (!nativeMetadata && edit.formula?.kind === 'normal') {
        applyXlsxFormulaMetadataAssignment(entries, {
            sheetId: edit.sheetId,
            cell: edit.cell,
            content: edit.content,
            formula: edit.formula,
        });
    }
    if (existingCell?.formula?.kind === 'dynamicArray' && edit.formula?.kind !== 'dynamicArray') {
        cleanupUnusedXlsxDynamicArrayMetadata(entries, inspection);
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(changedArchiveParts(before, entries));
}
const MAX_FORMULA_GROUP_CELLS = 100_000;
function synchronizeSharedFormulaFollowers(sheetData, namespaceUri, masterCell, sharedIndex, rawRange) {
    const range = parseXlsxCellRangeReference(rawRange);
    const size = (range.end.row - range.start.row + 1) * (range.end.column - range.start.column + 1);
    if (size > MAX_FORMULA_GROUP_CELLS) {
        throw new RangeError(`XLSX shared formula range exceeds ${MAX_FORMULA_GROUP_CELLS} cells: ${range.reference}`);
    }
    for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex += 1) {
        const row = ensureXlsxRow(sheetData, namespaceUri, rowIndex);
        for (let column = range.start.column; column <= range.end.column; column += 1) {
            const reference = Object.freeze({ row: rowIndex, column });
            const address = formatXlsxCellReference(reference);
            if (address === masterCell)
                continue;
            const cell = ensureXlsxCell(row, namespaceUri, reference);
            removeFormulaElement(cell, namespaceUri);
            const storageType = getOoxmlAttribute(cell, undefined, 't');
            if (storageType === 'inlineStr') {
                removeCellChildren(cell, namespaceUri, new Set(['is']));
                setOoxmlAttribute(cell, ooxmlName('', 't', ''), undefined);
            }
            else if (storageType === 's') {
                removeCellChildren(cell, namespaceUri, new Set(['v']));
                setOoxmlAttribute(cell, ooxmlName('', 't', ''), undefined);
            }
            const follower = ooxmlElement(ooxmlName(cell.name.prefix, 'f', namespaceUri), [
                { name: ooxmlName('', 't', ''), value: 'shared' },
                { name: ooxmlName('', 'si', ''), value: String(sharedIndex) },
            ]);
            const insertion = cell.children.findIndex((node) => node.kind === 'element'
                && node.name.namespaceUri === namespaceUri
                && (node.name.localName === 'v' || node.name.localName === 'is' || node.name.localName === 'extLst'));
            cell.children.splice(insertion < 0 ? cell.children.length : insertion, 0, follower);
        }
    }
}
function removeSharedFormulaFollowers(sheetData, namespaceUri, sharedIndex, masterCell) {
    for (const row of childOoxmlElements(sheetData, namespaceUri, 'row')) {
        for (const cell of childOoxmlElements(row, namespaceUri, 'c')) {
            if (getOoxmlAttribute(cell, undefined, 'r') === masterCell)
                continue;
            const formula = childOoxmlElements(cell, namespaceUri, 'f')[0];
            if (!formula || getOoxmlAttribute(formula, undefined, 't') !== 'shared'
                || getOoxmlAttribute(formula, undefined, 'si') !== String(sharedIndex))
                continue;
            removeFormulaElement(cell, namespaceUri);
            if (xlsxCellHasNoSemanticContent(cell))
                row.children.splice(row.children.indexOf(cell), 1);
        }
        if (xlsxRowHasNoSemanticContent(row))
            sheetData.children.splice(sheetData.children.indexOf(row), 1);
    }
}
function removeFormulaElement(cell, namespaceUri) {
    removeCellChildren(cell, namespaceUri, new Set(['f']));
}
function removeCellChildren(cell, namespaceUri, names) {
    cell.children = cell.children.filter((node) => !(node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && names.has(node.name.localName)));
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
    for (let index = 0; index < left.byteLength; index += 1) {
        if (left[index] !== right[index])
            return false;
    }
    return true;
}
function validateCellPropertiesEdit(edit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    parseXlsxCellReference(edit.cell);
    for (const [name, value] of Object.entries({
        styleIndex: edit.styleIndex,
        cellMetadataIndex: edit.cellMetadataIndex,
        valueMetadataIndex: edit.valueMetadataIndex,
    })) {
        if (value !== undefined && value !== null
            && (!Number.isSafeInteger(value) || value < 0 || value > 0xFFFF_FFFF)) {
            throw new TypeError(`XLSX cell ${name} must be an unsigned 32-bit integer or null`);
        }
    }
    if (edit.phonetic !== undefined && edit.phonetic !== null && typeof edit.phonetic !== 'boolean') {
        throw new TypeError('XLSX cell phonetic must be a boolean or null');
    }
}
function validateMetadataReference(value, available, name) {
    if (value === undefined || value === null)
        return;
    if (value < 1 || value > available) {
        throw new RangeError(`XLSX cell ${name} is outside the metadata table: ${value}`);
    }
}
function setNullableAttribute(element, name, value) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function setNullableBoolean(element, name, value) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : value ? '1' : '0');
}
