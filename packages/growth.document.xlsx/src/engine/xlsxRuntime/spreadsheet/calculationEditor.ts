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
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import type { FormulaValue } from './calculationTypes.js';
import type { ProjectedGrid } from './worksheetGridXml.js';
import type { XlsxDynamicArrayMetadataModel } from './spreadsheetTypes.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { serializeXlsxNumberLiteral } from '@mokrew/document/xlsx/formula-language';
import { ensureXlsxDynamicArrayMetadata, writeXlsxDynamicArrayUris } from './formulaMetadata.js';
import { prepareFieldErrorCaches } from './richValueEditor.js';
import { encodeSpreadsheetText } from './spreadsheetText.js';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference } from './cellReference.js';
import { activeGrid, usesAlternateGrid, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent } from './worksheetGridXml.js';
import { calculateXlsxWorkbook, requiresSpillRecalculation } from './formulaCalculation.js';
import { inspectXlsxPackage } from './package.js';
import { rebuildXlsxCalculationChain } from './calculationChain.js';
import { applyXlsxCalculationPropertiesEdit, parseXlsxWorkbookModel } from './workbookModel.js';

/**
 * Recalculates supported formulas and writes only their cached results. Formula
 * elements, style/metadata attributes, and unrelated worksheet markup remain
 * untouched, so the mutation is safe for shared and array formula groups.
 */
export function recalculateXlsxWorkbook(entries: Map<string, Uint8Array>, options = {}) {
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const calculation = calculateXlsxWorkbook(entries, { ...options, preserveUnavailable: true });
    const targets = new Set(calculation.targets);
    const unavailable = new Set(calculation.unavailable);
    let omittedSpill = false;
    const changed = new Set<string>();

    for (const sheet of workbook.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = document.children.find((node) => node.kind === 'element');
        if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet')
            throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
        const active = usesAlternateGrid(root) ? activeGrid(root, inspection.profile.spreadsheetml, false) : undefined;
        const sheetData = active?.data ?? firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetData');
        if (!sheetData) throw new Error('XLSX worksheet sheetData is missing');
        for (const row of resolveXlsxRows(sheetData, inspection.profile.spreadsheetml)) {
          for (const {element:cell, address:reference} of resolveXlsxCells(row.element, row.index, inspection.profile.spreadsheetml)) {
            if (!firstOoxmlElement(cell, inspection.profile.spreadsheetml, 'f'))
                continue;
            const key = sheet.id + '!' + reference;
            if (targets.has(key) && !unavailable.has(key)) {
                const result = calculation.value(sheet.id, reference);
                omittedSpill ||= requiresSpillRecalculation(result);
                writeFormulaCache(cell, inspection.profile.spreadsheetml, result, false, active);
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

// A cell and each of its f/v/is children can live in different MCE scopes.
// Resolve each semantic node independently, never search an inactive branch
// by tag name or write a second v beside an already selected value.
function sourceChild(view: OoxmlXmlElement, namespace: string, key: string, active?: ProjectedGrid) {
    const child = firstOoxmlElement(view, namespace, key);
    return child && active ? active.original(child) : child;
}
function physicalParent(node: OoxmlXmlElement, target: OoxmlXmlNode): OoxmlXmlElement|undefined {
    if (node.children.includes(target)) return node;
    for (const child of node.children) {
        if (child.kind !== 'element') continue;
        const parent = physicalParent(child, target);
        if (parent) return parent;
    }
    return undefined;
}
function writeFormulaCache(view: OoxmlXmlElement, namespaceUri: string, result: FormulaValue, arrayFollower = false, active?: ProjectedGrid) {
    const cell = active?.original(view) ?? view;
    const existingValue = sourceChild(view, namespaceUri, 'v', active);
    const existingInline = arrayFollower && sourceChild(view, namespaceUri, 'is', active);
    const cache = cacheEncoding(result);
    setOoxmlAttribute(cell, ooxmlName('', 't', ''), cache.type);
    if (existingInline) {
        const parent = physicalParent(cell, existingInline);
        if (!parent) throw new Error('XLSX cell child has no XML parent');
        parent.children.splice(parent.children.indexOf(existingInline), 1);
    }
    if (existingValue) {
        if (existingValue.children.some((child) => child.kind === 'element'))
            throw new Error('Cannot overwrite structured XLSX formula cache content');
        if (cache.value === undefined) {
            const parent = physicalParent(cell, existingValue);
            if (!parent) throw new Error('XLSX cell child has no XML parent');
            parent.children.splice(parent.children.indexOf(existingValue), 1);
            return;
        }
        // Keep local namespace declarations, processing instructions and comments.
        const nodes:OoxmlXmlNode[] = existingValue.children.filter((node) => node.kind !== 'text' && node.kind !== 'cdata');
        nodes.unshift({ kind: 'text', value: cache.value });
        existingValue.children = nodes;
        return;
    }
    if (cache.value === undefined) return;
    const formula = sourceChild(view, namespaceUri, 'f', active);
    const owner = formula ? physicalParent(cell, formula) : cell;
    if (!owner) throw new Error('XLSX cell child has no XML parent');
    const prefix = cell.name.prefix;
    const valueElement = ooxmlElement(ooxmlName(prefix, 'v', namespaceUri), [], [
        { kind: 'text', value: cache.value },
    ]);
    // A nested Choice may shadow the cell's prefix, and a declaration on f
    // itself is not inherited by the sibling cache.
    if (owner !== cell) setOoxmlAttribute(valueElement, prefix
        ? ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns) : ooxmlName('', 'xmlns', OOXML_NAMESPACE.xmlns), namespaceUri);
    owner.children.splice(formula ? owner.children.indexOf(formula) + 1 : 0, 0, valueElement);
}

type CacheWrite = {
    sheetId:string;reference:string;result:FormulaValue;
    restoreDynamic?:boolean;dynamicUriEdit?:XlsxDynamicArrayMetadataModel;metadataOnly?:boolean;
    arrayFollower?:boolean;retireFollower?:boolean;dynamicRange?:string;fieldError?:{field:string;propagated:boolean};
};
export function writeXlsxFormulaCaches(entries: Map<string, Uint8Array>,
    workbook:{sheets:readonly {id:string;partPath:string}[]}, edits:readonly CacheWrite[]) {
    if (!edits.length) return;
    const inspection = inspectXlsxPackage(entries);
    const namespace = inspection.profile.spreadsheetml;
    const restored = edits.some(edit => edit.restoreDynamic)
        ? ensureXlsxDynamicArrayMetadata(entries, inspection) : undefined;
    let omittedSpill = false;
    const errors = prepareFieldErrorCaches(entries,inspection,edits.flatMap(edit=>edit.fieldError?[edit.fieldError]:[]));
    function writeResult(view: OoxmlXmlElement,update: CacheWrite,active?: ProjectedGrid) {
        if (update.fieldError && !errors) throw new Error('XLSX field error binding is missing');
        if (errors && update.fieldError) errors.bind(active?.original(view) ?? view,update.fieldError);
        const result:FormulaValue = update.fieldError ? {kind:'error',code:'#VALUE!'} : update.result;
        writeFormulaCache(view,namespace,result,update.arrayFollower,active);
    }
    writeXlsxDynamicArrayUris(entries, namespace, edits.flatMap(edit=>edit.dynamicUriEdit?[edit.dynamicUriEdit]:[]));
    for (const [sheetId, updates] of Map.groupBy(edits, edit => edit.sheetId)) {
        const sheet = workbook.sheets.find((sheet) => sheet.id === sheetId);
        if (!sheet) continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = document.children.find(node => node.kind === 'element');
        if (!root) throw new Error('Missing XLSX worksheet root');
        const active = usesAlternateGrid(root) ? activeGrid(root, namespace, false) : undefined;
        const sheetData = active?.originalData ?? firstOoxmlElement(root, namespace, 'sheetData');
        if (!sheetData) throw new Error('XLSX worksheet sheetData is missing');
        const results = new Map(updates.map(edit => [edit.reference, edit]));
        let removed=false;
        for (const row of resolveXlsxRows(active?.data ?? sheetData, namespace)) {
            const rowCells=resolveXlsxCells(row.element, row.index, namespace);
            for (const [index,{element:view, address:reference}] of rowCells.entries()) {
                const cell = active?.original(view) ?? view;
                const update = results.get(reference);
                if (!update) continue;
                const formula = sourceChild(view, namespace, 'f', active);
                if (update.restoreDynamic && formula) {
                    if (getOoxmlAttribute(cell, undefined, 'cm') !== undefined)
                        throw new Error('Cannot replace existing cell metadata on a recovered dynamic array');
                    if (!restored) throw new Error('Missing XLSX dynamic array metadata');
                    setOoxmlAttribute(cell, ooxmlName('', 'cm', ''), String(restored.cellMetadataIndex));
                    if (update.metadataOnly) {
                        results.delete(reference);
                        continue;
                    }
                }
                if (update.dynamicRange && formula) setOoxmlAttribute(formula, ooxmlName('', 'ref', ''), update.dynamicRange);
                if (update.arrayFollower || formula) {
                    omittedSpill ||= requiresSpillRecalculation(update.result);
                    writeResult(view,update,active);
                    if (update.retireFollower && !formula && xlsxCellHasNoSemanticContent(cell)) {
                        const parent = active ? physicalParent(active.original(row.element) ?? row.element,cell) : row.element;
                        if (!parent) throw new Error('XLSX cell child has no XML parent');
                        const next = rowCells[index+1];
                        // Positionless cells derive their column from the preceding
                        // physical cell. Pin that address before dropping its neighbor.
                        if (next && getOoxmlAttribute(next.element, undefined, 'r')===undefined)
                            setOoxmlAttribute(active?.original(next.element) ?? next.element, ooxmlName('', 'r', ''), next.address);
                        parent.children.splice(parent.children.indexOf(cell),1);
                        removed=true;
                    }
                }
                results.delete(reference);
            }
        }
        const missing = [...results.values()].filter(edit => edit.arrayFollower && edit.result.kind !== 'blank');
        for (const update of missing) {
            omittedSpill ||= requiresSpillRecalculation(update.result);
            const address = parseXlsxCellReference(update.reference);
            const row = ensureXlsxRow(sheetData, namespace, address.row);
            writeResult(ensureXlsxCell(row, namespace, address),update);
        }
        if (missing.length || removed) updateXlsxWorksheetDimension(root, sheetData, namespace,
            active && activeGrid(root, namespace, false));
        writeXlsxPartTree(entries, sheet.partPath, document);
    }
    errors?.finish();
    if (omittedSpill) applyXlsxCalculationPropertiesEdit(entries, {
        fullCalculationOnLoad: true, calculationCompleted: false, calculateOnSave: true, forceFullCalculation: true,
    });
}

function cacheEncoding(result: import('./calculationTypes.js').FormulaValue) {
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
