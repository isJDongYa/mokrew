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
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxFormulaSpace } from './formula.js';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { tableAlternative } from './cacheTableExtensions.js';
import { readXlsxTableIdentity } from './objectIdentity.js';
import { selectedFilterChild } from './filterAlternates.js';
import { parseXlsxAutoFilter, parseXlsxSortState } from './filter.js';

type WorksheetTableContext = {
    stableSheetId: string; namespaceUri: string; worksheetPart: string;
    relationshipAttributeNamespace: string; documentRelationshipNamespace: string;
};
export type WorksheetTable = ReturnType<typeof parseTablePart>;

export function parseXlsxWorksheetTables(entries: OoxmlArchiveEntries, worksheetRoot: OoxmlXmlElement, context: WorksheetTableContext) {
    const containers = childOoxmlElements(worksheetRoot, context.namespaceUri, 'tableParts');
    if (containers.length > 1)
        throw new Error('Duplicate XLSX tableParts element');
    if (!containers[0])
        return Object.freeze([]);
    const elements = childOoxmlElements(containers[0]);
    if (elements.some((element) => element.name.namespaceUri !== context.namespaceUri || element.name.localName !== 'tablePart'))
        throw new Error('XLSX tableParts contains an unsupported child');
    const rawCount = getOoxmlAttribute(containers[0], undefined, 'count');
    if (rawCount !== undefined && (!/^\d+$/u.test(rawCount) || Number(rawCount) !== elements.length))
        throw new Error(`XLSX tableParts count does not match its children: ${rawCount}`);
    const relationships = readXlsxPackageGraph(entries).relationshipSets
        .find(({ sourcePart }) => sourcePart === context.worksheetPart)?.relationships ?? [];
    const seenNames = new Set<string>();
    return Object.freeze(elements.map((element, index) => {
        const relationshipId = getOoxmlAttribute(element, context.relationshipAttributeNamespace, 'id');
        if (!relationshipId)
            throw new Error('XLSX tablePart relationship id is required');
        const relationship = relationships.find(({ id }) => id === relationshipId);
        if (!relationship || relationship.targetMode !== 'Internal'
            || relationship.type !== `${context.documentRelationshipNamespace}/table`)
            throw new Error(`XLSX table relationship is invalid: ${relationshipId}`);
        return parseTablePart(entries, relationship.resolvedTarget, {
            ...context, relationshipId, index, seenNames,
        });
    }));
}

const columnFormats = ['headerRowDxfId', 'dataDxfId', 'totalsRowDxfId'];
const tableFormats = [...columnFormats, 'headerRowBorderDxfId', 'tableBorderDxfId', 'totalsRowBorderDxfId'];
function differentialIds(element: OoxmlXmlElement, fields: string[]) {
    const result: Record<string, number> = {};
    for (const key of fields) {
        const id = unsigned(element, key, false);
        if (id !== undefined) result[key] = id;
    }
    return result;
}

function parseTablePart(entries: OoxmlArchiveEntries, partPath: string, context: WorksheetTableContext & {relationshipId:string; index:number; seenNames:Set<string>}) {
    const document = inspectXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== context.namespaceUri || root.name.localName !== 'table')
        throw new Error(`XLSX table root is invalid: ${partPath}`);
    const numericId = unsigned(root, 'id', true);
    const displayName = required(root, 'displayName');
    const name = getOoxmlAttribute(root, '', 'name') ?? displayName;
    const connectionId = unsigned(root, 'connectionId', false);
    const normalized = name.toLocaleLowerCase('und');
    if (context.seenNames.has(normalized))
        throw new Error(`Duplicate XLSX table name in worksheet: ${name}`);
    context.seenNames.add(normalized);
    const range = parseXlsxCellRangeReference(required(root, 'ref'));
    const columnsContainer = firstOoxmlElement(root, context.namespaceUri, 'tableColumns');
    if (!columnsContainer)
        throw new Error(`XLSX tableColumns is missing: ${name}`);
    const columnElements = childOoxmlElements(columnsContainer, context.namespaceUri, 'tableColumn');
    const count = unsigned(columnsContainer, 'count', false);
    if (count !== undefined && count !== columnElements.length)
        throw new Error(`XLSX tableColumns count does not match its children: ${name}`);
    const width = range.end.column - range.start.column + 1;
    if (width !== columnElements.length)
        throw new Error(`XLSX table column count does not match its range: ${name}`);
    const columnIds = new Set<number>();
    const columns = columnElements.map((column) => {
        const id = unsigned(column, 'id', true);
        if (columnIds.has(id))
            throw new Error(`Duplicate XLSX table column id: ${id}`);
        columnIds.add(id);
        const totalsRowFunction = getOoxmlAttribute(column, undefined, 'totalsRowFunction') ?? 'none';
        if (!TOTALS_ROW_FUNCTIONS.has(totalsRowFunction))
            throw new Error(`XLSX table totalsRowFunction is invalid: ${totalsRowFunction}`);
        const totalsRowLabel = getOoxmlAttribute(column, undefined, 'totalsRowLabel');
        const mapping = firstOoxmlElement(column,context.namespaceUri,'xmlColumnPr');
        const queryTableFieldId = unsigned(column,'queryTableFieldId',false);
        const calculatedColumnFormula = tableFormula(column, context.namespaceUri, 'calculatedColumnFormula');
        const totalsRowFormula = tableFormula(column, context.namespaceUri, 'totalsRowFormula');
        if (totalsRowFormula && totalsRowFunction !== 'custom')
            throw new Error(`XLSX table totals row formula requires custom function: ${name}`);
        if (totalsRowFunction === 'custom' && !totalsRowFormula)
            throw new Error(`XLSX table custom totals row function requires a formula: ${name}`);
        return Object.freeze({
            id,
            name: required(column, 'name'),
            ...differentialIds(column, columnFormats),
            ...(queryTableFieldId!==undefined ? {queryTableFieldId} : {}),
            ...(mapping ? {xmlColumn:Object.freeze({mapId:unsigned(mapping,'mapId',true),
                xpath:required(mapping,'xpath'),xmlDataType:required(mapping,'xmlDataType'),
                denormalized:booleanAttribute(mapping,'denormalized',false)})} : {}),
            totalsRowFunction,
            ...(totalsRowLabel !== undefined ? { totalsRowLabel } : {}),
            ...(calculatedColumnFormula ? { calculatedColumnFormula } : {}),
            ...(totalsRowFormula ? { totalsRowFormula } : {}),
        });
    });
    const style = firstOoxmlElement(root, context.namespaceUri, 'tableStyleInfo');
    const autoFilter = firstOoxmlElement(root, context.namespaceUri, 'autoFilter');
    const headerRowCount = unsigned(root, 'headerRowCount', false) ?? 1;
    const totalsRowCount = unsigned(root, 'totalsRowCount', false) ?? 0;
    const totalsRowShown = booleanAttribute(root, 'totalsRowShown', true);
    const height = range.end.row - range.start.row + 1;
    if (headerRowCount + totalsRowCount > height)
        throw new Error(`XLSX table row counts exceed its range: ${name}`);
    if (autoFilter && headerRowCount === 0)
        throw new Error(`XLSX table autoFilter requires a header row: ${name}`);
    const id = `${context.stableSheetId}:table:${readXlsxTableIdentity(root) ?? partPath}`;
    const filter = autoFilter && parseXlsxAutoFilter(selectedFilterChild(root,autoFilter), context.namespaceUri, `${id}:auto-filter`);
    const sortState = parseXlsxSortState(selectedFilterChild(root,firstOoxmlElement(root,context.namespaceUri,'sortState')),
        context.namespaceUri,id+':sort',{root,range,headerRowCount,totalsRowCount,columns});
    const filterReference = range.startCell + ':' + formatXlsxCellReference({
        row: range.end.row - totalsRowCount, column: range.end.column,
    });
    if (filter?.reference && filter.reference!==parseXlsxCellRangeReference(filterReference).reference)
        throw new Error('XLSX table autoFilter does not match its data range: '+name);
    if (filter?.columns.some(column=>column.columnId>=width))
        throw new Error('XLSX filter column outside table range: '+name);
    return Object.freeze({
        id,
        numericId,
        ...tableAlternative(root,partPath),
        ...differentialIds(root, tableFormats),
        ...(connectionId===undefined ? {} : {connectionId}),
        ...(sortState ? {sortState} : {}),
        name,
        displayName,
        range: range.reference,
        headerRowCount,
        totalsRowCount,
        totalsRowShown,
        autoFilter: Boolean(autoFilter),
        ...(filter ? {filter: Object.freeze({...filter,reference:filter.reference ?? filterReference})} : {}),
        columns: Object.freeze(columns),
        ...(style ? { style: Object.freeze({
            name: getOoxmlAttribute(style, undefined, 'name') ?? '',
            showFirstColumn: booleanAttribute(style, 'showFirstColumn', false),
            showLastColumn: booleanAttribute(style, 'showLastColumn', false),
            showRowStripes: booleanAttribute(style, 'showRowStripes', false),
            showColumnStripes: booleanAttribute(style, 'showColumnStripes', false),
        }) } : {}),
        partPath,
        relationshipId: context.relationshipId,
    });
}
const TOTALS_ROW_FUNCTIONS = new Set([
    'none', 'sum', 'min', 'max', 'average', 'count', 'countNums', 'stdDev', 'var', 'custom',
]);
function tableFormula(column: OoxmlXmlElement, namespaceUri: string, localName: string) {
    const elements = childOoxmlElements(column, namespaceUri, localName);
    if (elements.length > 1)
        throw new Error(`XLSX table column contains duplicate ${localName}`);
    if (!elements[0])
        return undefined;
    const xmlSpace = readXlsxFormulaSpace(elements[0]);
    return Object.freeze({
        text: elementText(elements[0]),
        ...(xmlSpace !== undefined && { xmlSpace }),
        array: booleanAttribute(elements[0], 'array', false),
    });
}
function elementText(element: OoxmlXmlElement): string {
    return element.children
        .filter((node) => node.kind === 'text' || node.kind === 'cdata')
        .map((node) => node.value)
        .join('');
}
function required(element: OoxmlXmlElement, name: string) {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined || !value)
        throw new Error(`XLSX table ${name} is required`);
    return value;
}
function unsigned(element: OoxmlXmlElement, name: string, requiredValue: true): number;
function unsigned(element: OoxmlXmlElement, name: string, requiredValue: false): number | undefined;
function unsigned(element: OoxmlXmlElement, name: string, requiredValue: boolean): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined) {
        if (requiredValue) throw new Error(`XLSX table ${name} is required`);
        return undefined;
    }
    if (!/^(?:\+?\d+|-0+)$/u.test(raw.trim()) || Number(raw)>0xFFFFFFFF)
        throw new Error(`XLSX table ${name} must be an unsigned integer: ${raw}`);
    return Number(raw) || 0;
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined) return fallback;
    if (value === '1' || value === 'true' || value === 'on') return true;
    if (value === '0' || value === 'false' || value === 'off') return false;
    throw new Error(`XLSX table ${name} must be boolean: ${value}`);
}
