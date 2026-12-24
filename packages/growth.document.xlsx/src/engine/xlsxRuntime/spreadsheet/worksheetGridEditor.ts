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
import type { XlsxWorksheetCellPropertiesEdit, XlsxWorksheetTypedCellEdit } from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { xlsxCalendarSystem } from './dateSerial.js';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference, } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { requireSheetData, ensureXlsxCell, ensureXlsxRow, pruneEmptyCell, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { validateXlsxTypedCellContent, writeXlsxTypedCellContent, } from './cellContent.js';
import { countXlsxSharedStrings } from './sharedStrings.js';
import { cleanupUnusedXlsxDynamicArrayMetadata, ensureXlsxDynamicArrayMetadata, } from './formulaMetadata.js';
import { applyXlsxFormulaMetadataAssignment, applyXlsxMetadataCellOperation, writeXlsxPlannedMetadata, } from './metadataEditor.js';
import { parseXlsxMetadataModel } from './metadata.js';
import { expandXlsxSharedFollowers, addXlsxSharedFollowers } from './formulaGroupEditor.js';
export function applyXlsxWorksheetCellPropertiesEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetCellPropertiesEdit): readonly string[] {
    validateCellPropertiesEdit(edit);
    if (edit.styleIndex === undefined
        && edit.cellMetadataIndex === undefined
        && edit.valueMetadataIndex === undefined
        && edit.phonetic === undefined)
        return Object.freeze([]);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose editable cells: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const metadata = parseXlsxMetadataModel(entries);
    validateMetadataReference(edit.cellMetadataIndex, metadata?.cellMetadata.length ?? 0, 'cellMetadataIndex');
    validateMetadataReference(edit.valueMetadataIndex, metadata?.valueMetadata.length ?? 0, 'valueMetadataIndex');
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const sheetData = requireSheetData(root, inspection.profile.spreadsheetml);
    const reference = parseXlsxCellReference(edit.cell);
    const row = ensureXlsxRow(sheetData, inspection.profile.spreadsheetml, reference.row);
    const cell = ensureXlsxCell(row, inspection.profile.spreadsheetml, reference);
    setNullableAttribute(cell, 's', edit.styleIndex);
    setNullableAttribute(cell, 'cm', edit.cellMetadataIndex);
    setNullableAttribute(cell, 'vm', edit.valueMetadataIndex);
    setNullableBoolean(cell, 'ph', edit.phonetic);
    pruneEmptyCell(sheetData, row, cell, reference, inspection.profile.spreadsheetml);
    updateXlsxWorksheetDimension(root, sheetData, inspection.profile.spreadsheetml);
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    return Object.freeze([sheet.partPath]);
}
export function applyXlsxWorksheetTypedCellEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetTypedCellEdit, nativeMetadata?:import('./metadataEditor.js').MetadataPlan): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const reference = parseXlsxCellReference(edit.cell);
    edit={...edit,cell:formatXlsxCellReference(reference)};
    const inspection = inspectXlsxPackage(entries);
    const sharedStringCount = countXlsxSharedStrings(entries, inspection.parts.sharedStrings, inspection.profile.spreadsheetml);
    const workbook = parseXlsxWorkbookModel(entries);
    validateXlsxTypedCellContent(edit.content, edit.formula, sharedStringCount, xlsxCalendarSystem(workbook), edit.cell);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose editable cells: ${sheet.name}`);
    const existingModel = parseXlsxWorksheetModel(entries, edit.sheetId, undefined, {workbook});
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const sheetData = requireSheetData(root, inspection.profile.spreadsheetml);
    const row = ensureXlsxRow(sheetData, inspection.profile.spreadsheetml, reference.row);
    const cell = ensureXlsxCell(row, inspection.profile.spreadsheetml, reference);
    const existingCell = existingModel.cells.find(({ reference: candidate }) => candidate === edit.cell);
    if (existingCell?.formula?.kind === 'shared') {
        expandXlsxSharedFollowers(sheetData,inspection.profile.spreadsheetml,existingModel,new Set([edit.cell]),undefined,edit.formula?.kind==='shared'?edit.formula.sharedIndex:undefined);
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
                if (!reference || !released.has(reference)) continue;
                writeXlsxTypedCellContent(follower, namespace, { kind:'blank' }, undefined, xlsxCalendarSystem(workbook), reference);
                if (xlsxCellHasNoSemanticContent(follower)) spillRow.children.splice(spillRow.children.indexOf(follower),1);
            }
            if (spillRow !== row && xlsxRowHasNoSemanticContent(spillRow)) sheetData.children.splice(sheetData.children.indexOf(spillRow),1);
        }
    }
    writeXlsxTypedCellContent(cell, inspection.profile.spreadsheetml, edit.content, edit.formula, xlsxCalendarSystem(workbook), edit.cell);
    if (edit.formula?.kind === 'shared') {
        addXlsxSharedFollowers(sheetData,inspection.profile.spreadsheetml,existingModel,edit.cell,edit.formula);
    }
    if (nativeMetadata) writeXlsxPlannedMetadata(entries, sheetData, inspection.profile.spreadsheetml, nativeMetadata);
    pruneEmptyCell(sheetData, row, cell, reference, inspection.profile.spreadsheetml);
    updateXlsxWorksheetDimension(root, sheetData, inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, sheet.partPath, document);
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
    // Validate the edited worksheet against the original workbook. Its
    // calculation chain is invalidated by the caller after this edit.
    parseXlsxWorksheetModel(entries, edit.sheetId, undefined, {workbook});
    return Object.freeze(diffXlsxPartState(before, entries));
}
function validateCellPropertiesEdit(edit: XlsxWorksheetCellPropertiesEdit): void {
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
function validateMetadataReference(value: number | null | undefined, available: number, name: 'cellMetadataIndex' | 'valueMetadataIndex'): void {
    if (value === undefined || value === null)
        return;
    if (value < 1 || value > available) {
        throw new RangeError(`XLSX cell ${name} is outside the metadata table: ${value}`);
    }
}
function setNullableAttribute(element: OoxmlXmlElement, name: string, value: number | null | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function setNullableBoolean(element: OoxmlXmlElement, name: string, value: boolean | null | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : value ? '1' : '0');
}
