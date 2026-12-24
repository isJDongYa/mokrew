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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  XlsxCellMutation, XlsxCellValue, XlsxDateSystem, XlsxFormulaEdit,
  XlsxTypedCellContentEdit, XlsxWorksheetEdit,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import {
  findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { formatXlsxCellReference, parseXlsxCellReference, } from './cellReference.js';
import { requireDirectGridContents } from './gridBranchMarkup.js';
import { activeGrid, usesAlternateGrid, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension, xlsxCellHasNoSemanticContent, xlsxRowHasNoSemanticContent, } from './worksheetGridXml.js';
import { validateXlsxTypedCellContent, writeXlsxTypedCellContent, } from './cellContent.js';
import { countXlsxSharedStrings } from './sharedStrings.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxFormulaMetadataAssignment, applyXlsxMetadataCellOperation, writeXlsxPlannedMetadata, } from './metadataEditor.js';
import { enforceXlsxDataValidationInputs } from './dataSemantics.js';
import { expandXlsxSharedFollowers, addXlsxSharedFollowers } from './formulaGroupEditor.js';
type ScalarWrites={kind:'scalarWrites';sheet:string;writes:readonly Omit<Extract<XlsxWorksheetEdit,{kind:'setCell'}>,'kind'>[]};
export function applyXlsxWorksheetEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetEdit | ScalarWrites, nativeMetadata?: import('./metadataEditor.js').MetadataPlan, validated = false): readonly string[] {
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const worksheet = workbook.sheets.find(({ id, name }) => id === edit.sheet || name === edit.sheet);
    if (!worksheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheet}`);
    if (worksheet.kind !== 'worksheet' || worksheet.capabilities.content !== 'grid-read-write') {
        throw new Error(`XLSX ${worksheet.kind} ${worksheet.name} does not expose an editable cell grid`);
    }
    const mutations = worksheetMutations(edit);
    const model=validated ? undefined : parseXlsxWorksheetModel(entries,worksheet.id);
    if (model) {
        enforceXlsxDataValidationInputs(model, mutations.map(mutation => ({
            reference: mutation.reference, value: mutationValue(mutation.content), ...optionalField('formula', mutation.formula),
        })));
    }
    const sharedStringCount = countXlsxSharedStrings(entries, inspection.parts.sharedStrings, inspection.profile.spreadsheetml);
    for (const mutation of mutations) {
        validateXlsxTypedCellContent(mutation.content, mutation.formula, sharedStringCount, workbook.properties.dateSystem, formatXlsxCellReference(mutation.reference));
    }
    const document = readXlsxPartTree(entries, worksheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root
        || root.name.namespaceUri !== inspection.profile.spreadsheetml
        || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${worksheet.partPath}`);
    }
    const namespace = inspection.profile.spreadsheetml;
    const compatible = usesAlternateGrid(root);
    const active = compatible ? activeGrid(root, namespace) : undefined;
    const sharedFormula='formula' in edit && edit.formula?.kind==='shared' ? edit.formula : undefined;
    const sheetData = active?.originalData ?? ensureSheetData(root, namespace);
    if (model && model.cells.some(c=>c.formula?.kind==='shared' && c.formula.role==='master')) {
        const targets=new Set(mutations.map(change=>formatXlsxCellReference(change.reference)));
        expandXlsxSharedFollowers(sheetData,namespace,model,targets,active,sharedFormula?.sharedIndex);
    }
    let changedCoordinates = false;
    if (validated && !compatible && !nativeMetadata) {
        changedCoordinates = writeScalarGrid(sheetData, namespace, mutations, workbook.properties.dateSystem);
    } else for (const mutation of mutations) {
        if (applyCellMutation(sheetData, namespace, mutation, workbook.properties.dateSystem, active)) changedCoordinates = true;
    }
    if (model && sharedFormula) {
        if (active) throw new Error('不能在兼容分支内创建共享公式组。');
        addXlsxSharedFollowers(sheetData,namespace,model,formatXlsxCellReference(itemAt(mutations, 0).reference),sharedFormula);
        changedCoordinates=true;
    }
    if (nativeMetadata) writeXlsxPlannedMetadata(entries, sheetData, namespace, nativeMetadata);
    if (changedCoordinates || nativeMetadata?.patches.length) {
        updateXlsxWorksheetDimension(root, sheetData, namespace, compatible ? activeGrid(root, namespace, false) : undefined);
    }
    const changed = new Set<string>();
    if (writeXlsxPartTree(entries, worksheet.partPath, document)) {
        changed.add(worksheet.partPath);
    }
    if (nativeMetadata) return Object.freeze([...changed].sort());
    for (const operation of ['edit', 'clearContents'] as const) {
        const addresses = mutations
            .filter(({ content }) => (content.kind === 'blank' ? 'clearContents' : 'edit') === operation)
            .map(({ reference }) => formatXlsxCellReference(reference));
        for (const partPath of applyXlsxMetadataCellOperation(entries, worksheet.partPath, addresses, operation)) {
            changed.add(partPath);
        }
    }
    for (const mutation of mutations) {
        if (mutation.formula?.kind !== 'normal')
            continue;
        for (const partPath of applyXlsxFormulaMetadataAssignment(entries, {
            sheetId: worksheet.id,
            cell: formatXlsxCellReference(mutation.reference),
            content: mutation.content,
            formula: mutation.formula,
        }))
            changed.add(partPath);
    }
    return Object.freeze([...changed].sort());
}
function worksheetMutations(edit: XlsxWorksheetEdit | ScalarWrites): readonly XlsxCellMutation[] {
    if (edit.kind === 'scalarWrites') return edit.writes.flatMap(write => worksheetMutations({...write,kind:'setCell'}));
    if (edit.kind === 'setCell') {
        validateCellValue(edit.value);
        return Object.freeze([Object.freeze({
                reference: parseXlsxCellReference(edit.cell),
                content: typedContent(edit.value, edit.formula),
                ...(edit.formula !== undefined ? { formula: edit.formula } : {}),
            })]);
    }
    const start = parseXlsxCellReference(edit.startCell);
    const mutations: XlsxCellMutation[] = [];
    for (let rowOffset = 0; rowOffset < edit.values.length; rowOffset += 1) {
        const row = itemAt(edit.values, rowOffset);
        for (let columnOffset = 0; columnOffset < row.length; columnOffset += 1) {
            const value = row[columnOffset];
            validateCellValue(value);
            const reference = Object.freeze({
                column: start.column + columnOffset,
                row: start.row + rowOffset,
            });
            formatXlsxCellReference(reference);
            mutations.push(Object.freeze({ reference, content: typedContent(value, undefined) }));
        }
    }
    return Object.freeze(mutations);
}
function validateCellValue(value: XlsxCellValue | undefined): void {
    if (typeof value === 'number' && !Number.isFinite(value)) {
        throw new TypeError('XLSX cell number must be finite');
    }
}
function typedContent(value: XlsxCellValue | undefined, formula: XlsxFormulaEdit | undefined): XlsxTypedCellContentEdit {
    if (value === null || value===undefined)
        return Object.freeze({ kind: 'blank' });
    if (typeof value === 'number')
        return Object.freeze({ kind: 'number', value });
    if (typeof value === 'boolean')
        return Object.freeze({ kind: 'boolean', value });
    if (formula === undefined) {
        const content: XlsxTypedCellContentEdit = { kind: 'inlineString', value: { kind: 'plain', text: value } };
        return Object.freeze(content);
    }
    return Object.freeze({ kind: 'formulaString', value });
}
function mutationValue(content: XlsxTypedCellContentEdit) {
    if (content.kind === 'blank')
        return '';
    if (content.kind === 'inlineString')
        return 'text' in content.value ? content.value.text : content.value.runs.map(run=>run.text).join('');
    return 'value' in content ? content.value : undefined;
}
// The lexical children may be Choice/Fallback or ProcessContent wrappers.
// Insert at the shallowest boundary between the active neighbours. Only
// descend into a wrapper if both neighbours are inside that same wrapper.
function insertActive(parent: OoxmlXmlElement, parents: WeakMap<OoxmlXmlElement, OoxmlXmlElement>, positions: Map<number, OoxmlXmlElement>, index: number, namespace: string, kind: string, address: string) {
    let before: OoxmlXmlElement | undefined, after: OoxmlXmlElement | undefined, low = -1, high = Infinity;
    for (const [key, node] of positions) {
        if (key < index && key > low) { low = key; before = node; }
        if (key > index && key < high) { high = key; after = node; }
    }
    let owner = parent;
    if (after) {
        const ancestors = new Set([parent]);
        for (let node = before; node && node !== parent; node = parents.get(node)) ancestors.add(node);
        let ancestor = parents.get(after);
        while (ancestor && !ancestors.has(ancestor)) {
            after = ancestor;
            ancestor = parents.get(after);
        }
        if (!ancestor) throw new Error('Detached XLSX grid element');
        owner = ancestor;
    }
    const position = after ? owner.children.indexOf(after) : owner.children.findIndex(node =>
        node.kind === 'element' && node.name.namespaceUri === namespace && node.name.localName === 'extLst');
    const child = ooxmlElement(ooxmlName(parent.name.prefix, kind, namespace),
        [{ name: ooxmlName('', 'r', ''), value: address }]);
    owner.children.splice(position < 0 ? owner.children.length : position, 0, child);
    positions.set(index, child);
    parents.set(child, owner);
    return child;
}

function pinImplicit(next: OoxmlXmlElement|undefined, address: string) {
    if (next && getOoxmlAttribute(next, undefined, 'r') === undefined)
        setOoxmlAttribute(next, ooxmlName('', 'r', ''), address);
}
function ensureSheetData(root: OoxmlXmlElement, namespaceUri: string): OoxmlXmlElement {
    const existing = firstOoxmlElement(root, namespaceUri, 'sheetData');
    if (existing)
        return existing;
    const nested = findOoxmlElements(root, namespaceUri, 'sheetData');
    if (nested.length === 1)
        return itemAt(nested, 0);
    if (nested.length > 1)
        throw new Error('XLSX worksheet has multiple MCE candidate sheetData elements');
    const sheetData = ooxmlElement(ooxmlName(root.name.prefix, 'sheetData', namespaceUri));
    const desiredOrder = requireWorksheetChildOrder('sheetData');
    const insertionIndex = root.children.findIndex((child) => child.kind === 'element'
        && child.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(child.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
    root.children.splice(insertionIndex >= 0 ? insertionIndex : root.children.length, 0, sheetData);
    return sheetData;
}
// A single merge over the existing elements and sorted pending coordinates.
// Preserve comments, extension nodes, unknown attributes and implicit addresses.
function mergeGridElements<T>(parent: OoxmlXmlElement, namespace: string, tag: string, positions: Map<OoxmlXmlElement, number>, updates: ReadonlyMap<number,T>,
    address: (key:number)=>string, apply:(node:OoxmlXmlElement|undefined,update:T,key:number)=>OoxmlXmlElement|undefined) {
    const pending = [...updates.keys()].sort((a,b) => a-b);
    const output: OoxmlXmlElement['children'][number][] = [];
    let index = 0;
    let previous = 0;
    function emit(key: number, element?: OoxmlXmlElement) {
        const update = updates.get(key);
        const result = update === undefined ? element : apply(element,update,key);
        if (!result) return;
        if (!element || (key !== previous + 1 && getOoxmlAttribute(result,undefined,'r') === undefined))
            setOoxmlAttribute(result,ooxmlName('','r',''),address(key));
        previous = key;
        output.push(result);
    }
    function insertUntil(end: number) {
        while (index < pending.length && itemAt(pending, index) < end) emit(itemAt(pending, index++));
    }
    for (const child of parent.children) {
        const key = child.kind==='element' ? positions.get(child) : undefined;
        if (key === undefined || child.kind!=='element') {
            if (child.kind === 'element' && child.name.namespaceUri === namespace && child.name.localName !== tag)
                insertUntil(Infinity);
            output.push(child);
            continue;
        }
        insertUntil(key);
        if (pending[index] === key) index++;
        emit(key,child);
    }
    insertUntil(Infinity);
    parent.children = output;
}

function writeScalarGrid(data: OoxmlXmlElement, namespace: string, mutations: readonly XlsxCellMutation[], dateSystem: XlsxDateSystem) {
    const rows = new Map(resolveXlsxRows(data,namespace).map(row => [row.element,row.index]));
    const grouped = Map.groupBy(mutations,m => m.reference.row);
    let changed = false;
    mergeGridElements(data,namespace,'row',rows,grouped,String,(existing,writes,index: number) => {
        const row = existing ?? ooxmlElement(ooxmlName(data.name.prefix,'row',namespace));
        const cells = new Map(resolveXlsxCells(row,index,namespace).map(cell => [cell.element,cell.reference.column]));
        const columns = new Map(writes.map((write) => [write.reference.column,write]));
        const address = (column: number) => formatXlsxCellReference({row:index,column});
        mergeGridElements(row,namespace,'c',cells,columns,address,(prior,write,column) => {
            const cell = prior ?? ooxmlElement(ooxmlName(row.name.prefix,'c',namespace));
            writeXlsxTypedCellContent(cell,namespace,write.content,write.formula,dateSystem,address(column));
            const remove = xlsxCellHasNoSemanticContent(cell);
            if (prior ? remove : !remove) changed = true;
            return remove ? undefined : cell;
        });
        return xlsxRowHasNoSemanticContent(row) ? undefined : row;
    });
    return changed;
}

function applyCellMutation(sheetData: OoxmlXmlElement, namespace: string, mutation: XlsxCellMutation, dateSystem: XlsxDateSystem, active: ReturnType<typeof activeGrid>) {
    const reference = formatXlsxCellReference(mutation.reference);
    const { row: index, column } = mutation.reference;
    let row: OoxmlXmlElement, existing: OoxmlXmlElement | undefined, cell: OoxmlXmlElement;
    if (active) {
        row = active.rows.get(index) ?? insertActive(sheetData, active.parents, active.rows, index, namespace, 'row', String(index));
        const cells = active.columns.get(index) ?? new Map<number,OoxmlXmlElement>();
        active.columns.set(index, cells);
        existing = cells.get(column);
        if (existing) requireDirectGridContents(existing, namespace);
        cell = existing ?? insertActive(row, active.parents, cells, column, namespace, 'c', reference);
    } else {
        row = ensureXlsxRow(sheetData, namespace, index);
        existing = resolveXlsxCells(row, index, namespace).find(({ address }) => address === reference)?.element;
        cell = existing ?? ensureXlsxCell(row, namespace, mutation.reference);
    }
    writeXlsxTypedCellContent(cell, namespace, mutation.content, mutation.formula, dateSystem, reference);
    const remove = xlsxCellHasNoSemanticContent(cell);
    if (remove) {
        const parent = active?.parents.get(cell) ?? row;
        parent.children.splice(parent.children.indexOf(cell), 1);
        if (active) {
            const cells = active.columns.get(index);
            cells?.delete(column);
            if (cells?.has(column + 1)) pinImplicit(cells.get(column + 1),
                formatXlsxCellReference({ row: index, column: column + 1 }));
        }
    }
    if (xlsxRowHasNoSemanticContent(row)) {
        const parent = active?.parents.get(row) ?? sheetData;
        parent.children.splice(parent.children.indexOf(row), 1);
        if (active) {
            active.rows.delete(index);
            active.columns.delete(index);
            pinImplicit(active.rows.get(index + 1), String(index + 1));
        }
    }
    return existing ? remove : !remove;
}
