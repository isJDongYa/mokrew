// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/calculationEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import {
    childOoxmlElements,
    firstOoxmlElement,
    getOoxmlAttribute,
    ooxmlElement,
    ooxmlName,
    parseOoxmlXml,
    serializeOoxmlXml,
    setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference } from './cellReference.js';
import { ensureXlsxCell, ensureXlsxRow, updateXlsxWorksheetDimension } from './worksheetGridXml.js';
import { calculateXlsxWorkbook } from './formulaCalculation.js';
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
        const source = readArchiveText(entries, sheet.partPath);
        const document = parseOoxmlXml(source, sheet.partPath);
        const root = document.children.find((node) => node.kind === 'element');
        if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet')
            throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
        for (const cell of childOoxmlElements(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetData'), inspection.profile.spreadsheetml, 'row')
            .flatMap((row) => childOoxmlElements(row, inspection.profile.spreadsheetml, 'c'))) {
            if (!firstOoxmlElement(cell, inspection.profile.spreadsheetml, 'f'))
                continue;
            const reference = getOoxmlAttribute(cell, undefined, 'r');
            if (!reference)
                throw new Error(`XLSX formula cell reference is missing in ${sheet.name}`);
            const key = sheet.id + '!' + reference;
            if (targets.has(key) && !unavailable.has(key)) {
                const result = calculation.value(sheet.id, reference);
                omittedSpill ||= requiresSpillRecalculation(result);
                writeFormulaCache(cell, inspection.profile.spreadsheetml, result);
            }
        }
        const serialized = serializeOoxmlXml(document);
        if (serialized !== source) {
            writeArchiveText(entries, sheet.partPath, serialized);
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
    const namespace = inspectXlsxPackage(entries).profile.spreadsheetml;
    let omittedSpill = false;
    for (const [sheetId, updates] of Map.groupBy(edits, edit => edit.sheetId)) {
        const sheet = workbook.sheets.find(sheet => sheet.id === sheetId);
        if (!sheet) continue;
        const document = parseOoxmlXml(readArchiveText(entries, sheet.partPath), sheet.partPath);
        const root = document.children.find(node => node.kind === 'element');
        const sheetData = firstOoxmlElement(root, namespace, 'sheetData');
        const results = new Map(updates.map(edit => [edit.reference, edit]));
        for (const row of childOoxmlElements(sheetData, namespace, 'row')) {
            for (const cell of childOoxmlElements(row, namespace, 'c')) {
                const reference = getOoxmlAttribute(cell, undefined, 'r');
                const update = results.get(reference);
                if (!update) continue;
                const formula = firstOoxmlElement(cell, namespace, 'f');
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
        writeArchiveText(entries, sheet.partPath, serializeOoxmlXml(document));
    }
    if (omittedSpill) applyXlsxCalculationPropertiesEdit(entries, {
        fullCalculationOnLoad: true, calculationCompleted: false, calculateOnSave: true, forceFullCalculation: true,
    });
}

function requiresSpillRecalculation(result) {
    return result.kind === 'error' && result.code === '#SPILL!';
}

function cacheEncoding(result) {
    if (result.kind === 'number')
        return { value: String(result.value) };
    if (result.kind === 'boolean')
        return { type: 'b', value: result.value ? '1' : '0' };
    if (result.kind === 'text')
        return { type: 'str', value: result.value };
    if (result.kind === 'error' && !requiresSpillRecalculation(result))
        return { type: 'e', value: result.code };
    return {};
}
