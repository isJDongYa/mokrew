// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/calculationEditor.mjs
import { serializeXlsxNumberLiteral } from '@mokrew/document/xlsx/formula-language';
import { ensureXlsxDynamicArrayMetadata, writeXlsxDynamicArrayUris } from './formulaMetadata.js';
import { encodeSpreadsheetText } from './spreadsheetText.js';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import {
    firstOoxmlElement, getOoxmlAttribute,
    ooxmlElement,
    ooxmlName,
    parseOoxmlXml,
    serializeOoxmlXml,
    setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference } from './cellReference.js';
import { ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension } from './worksheetGridXml.js';
import { calculateXlsxWorkbook, requiresSpillRecalculation } from './formulaCalculation.js';
import { inspectXlsxPackage } from './package.js';
import { rebuildXlsxCalculationChain } from './calculationChain.js';
import { applyXlsxCalculationPropertiesEdit, parseXlsxWorkbookModel } from './workbookModel.js';

/**
 * Recalculates supported formulas and writes only their cached results. Formula
 * elements, style/metadata attributes, and unrelated worksheet markup remain
 * untouched, so the mutation is safe for shared and array formula groups.
 */
export function recalculateXlsxWorkbook(entries, options = {}) {
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const calculation = calculateXlsxWorkbook(entries, { ...options, preserveUnavailable: true });
    const targets = new Set(calculation.targets);
    const unavailable = new Set(calculation.unavailable);
    let omittedSpill = false;
    const changed = new Set();

    for (const sheet of workbook.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = document.children.find((node) => node.kind === 'element');
        if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet')
            throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
        const sheetData = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetData');
        for (const row of resolveXlsxRows(sheetData, inspection.profile.spreadsheetml)) {
          for (const {element:cell, address:reference} of resolveXlsxCells(row.element, row.index, inspection.profile.spreadsheetml)) {
            if (!firstOoxmlElement(cell, inspection.profile.spreadsheetml, 'f'))
                continue;
            const key = sheet.id + '!' + reference;
            if (targets.has(key) && !unavailable.has(key)) {
                const result = calculation.value(sheet.id, reference);
                omittedSpill ||= requiresSpillRecalculation(result);
                writeFormulaCache(cell, inspection.profile.spreadsheetml, result);
            }
          }
        }
        if (writeXlsxPartTree(entries, sheet.partPath, document)) {
            changed.add(sheet.partPath);
        }
    }

    for (const partPath of rebuildXlsxCalculationChain(entries))
        changed.add(partPath);
    for (const partPath of applyXlsxCalculationPropertiesEdit(entries, {
        fullCalculationOnLoad: omittedSpill,
        calculationCompleted: !omittedSpill,
        calculateOnSave: true,
        forceFullCalculation: omittedSpill,
    })) changed.add(partPath);

    return Object.freeze({
        changedParts: Object.freeze([...changed].sort()),
        diagnostics: calculation.diagnostics,
        order: calculation.order,
    });
}

function writeFormulaCache(cell, namespaceUri, result, arrayFollower = false) {
    const existingValue = firstOoxmlElement(cell, namespaceUri, 'v');
    const existingInline = arrayFollower && firstOoxmlElement(cell, namespaceUri, 'is');
    cell.children = cell.children.filter((node) => node !== existingValue && node !== existingInline);
    const cache = cacheEncoding(result);
    setOoxmlAttribute(cell, ooxmlName('', 't', ''), cache.type);
    if (cache.value === undefined)
        return;
    const valueElement = ooxmlElement(ooxmlName(cell.name.prefix, 'v', namespaceUri), [], [
        { kind: 'text', value: cache.value },
    ]);
    const formulaIndex = cell.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'f');
    cell.children.splice(formulaIndex < 0 ? 0 : formulaIndex + 1, 0, valueElement);
}

export function writeXlsxFormulaCaches(entries, workbook, edits) {
    if (!edits.length) return;
    const inspection = inspectXlsxPackage(entries);
    const namespace = inspection.profile.spreadsheetml;
    const restored = edits.some(edit => edit.restoreDynamic)
        ? ensureXlsxDynamicArrayMetadata(entries, inspection) : undefined;
    let omittedSpill = false;
    writeXlsxDynamicArrayUris(entries, namespace, edits.filter(edit => edit.dynamicUriEdit).map(edit => edit.dynamicUriEdit));
    for (const [sheetId, updates] of Map.groupBy(edits, edit => edit.sheetId)) {
        const sheet = workbook.sheets.find(sheet => sheet.id === sheetId);
        if (!sheet) continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = document.children.find(node => node.kind === 'element');
        const sheetData = firstOoxmlElement(root, namespace, 'sheetData');
        const results = new Map(updates.map(edit => [edit.reference, edit]));
        for (const row of resolveXlsxRows(sheetData, namespace)) {
            for (const {element:cell, address:reference} of resolveXlsxCells(row.element, row.index, namespace)) {
                const update = results.get(reference);
                if (!update) continue;
                const formula = firstOoxmlElement(cell, namespace, 'f');
                if (update.restoreDynamic && formula) {
                    if (getOoxmlAttribute(cell, undefined, 'cm') !== undefined)
                        throw new Error('Cannot replace existing cell metadata on a recovered dynamic array');
                    setOoxmlAttribute(cell, ooxmlName('', 'cm', ''), String(restored.cellMetadataIndex));
                    if (update.metadataOnly) {
                        results.delete(reference);
                        continue;
                    }
                }
                if (update.dynamicRange && formula) setOoxmlAttribute(formula, ooxmlName('', 'ref', ''), update.dynamicRange);
                if (update.arrayFollower || formula) {
                    omittedSpill ||= requiresSpillRecalculation(update.result);
                    writeFormulaCache(cell, namespace, update.result, update.arrayFollower);
                }
                results.delete(reference);
            }
        }
        const missing = [...results.values()].filter(edit => edit.arrayFollower && edit.result.kind !== 'blank');
        for (const update of missing) {
            omittedSpill ||= requiresSpillRecalculation(update.result);
            const address = parseXlsxCellReference(update.reference);
            const row = ensureXlsxRow(sheetData, namespace, address.row);
            writeFormulaCache(ensureXlsxCell(row, namespace, address), namespace, update.result, true);
        }
        if (missing.length) updateXlsxWorksheetDimension(root, sheetData, namespace);
        writeXlsxPartTree(entries, sheet.partPath, document);
    }
    if (omittedSpill) applyXlsxCalculationPropertiesEdit(entries, {
        fullCalculationOnLoad: true, calculationCompleted: false, calculateOnSave: true, forceFullCalculation: true,
    });
}

function cacheEncoding(result) {
    if (result.kind === 'number')
        return { value: serializeXlsxNumberLiteral(result.value) };
    if (result.kind === 'boolean')
        return { type: 'b', value: result.value ? '1' : '0' };
    if (result.kind === 'text')
        return { type: 'str', value: encodeSpreadsheetText(result.value) };
    if (result.kind === 'error' && !requiresSpillRecalculation(result))
        return { type: 'e', value: result.code };
    return {};
}
