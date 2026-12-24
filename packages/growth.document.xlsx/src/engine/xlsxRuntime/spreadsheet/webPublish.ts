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
import {isList} from './array.js';
import type { XlsxWebPublishItemModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
export const XLSX_WEB_SOURCE_TYPES = Object.freeze([
    'sheet', 'printArea', 'autoFilter', 'range', 'chart', 'pivotTable', 'query', 'label',
]);
const MAX_WEB_PUBLISH_ITEMS = 100_000;
export function parseXlsxWebPublishItems(container: OoxmlXmlElement | undefined, namespaceUri: string, stableSheetId?: string): readonly XlsxWebPublishItemModel[] {
    if (!container)
        return Object.freeze([]);
    const itemName = stableSheetId ? 'webPublishItem' : 'webPublishObject';
    const elements = childOoxmlElements(container);
    if (elements.length === 0)
        throw new Error('XLSX ' + itemName + 's must contain at least one ' + itemName);
    if (elements.length > MAX_WEB_PUBLISH_ITEMS) {
        throw new RangeError(`XLSX web publish item count exceeds ${MAX_WEB_PUBLISH_ITEMS}`);
    }
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri
        || element.name.localName !== itemName)) {
        throw new Error('XLSX ' + itemName + 's contains an unsupported child');
    }
    const declaredCount = optionalUnsignedAttribute(container, 'count');
    if (declaredCount !== undefined && declaredCount !== elements.length) {
        throw new Error(`XLSX web publish count ${declaredCount} does not match ${elements.length} items`);
    }
    const ids = new Set<number>();
    const divIds = new Set<string>();
    return Object.freeze(elements.map((element, index) => {
        assertEmpty(element, itemName);
        const idNumber = requiredUnsignedAttribute(element, 'id');
        if (ids.has(idNumber))
            throw new Error(`Duplicate XLSX web publish item id: ${idNumber}`);
        ids.add(idNumber);
        const divId = requiredTextAttribute(element, 'divId', 'web publish div id');
        if (divIds.has(divId))
            throw new Error(`Duplicate XLSX web publish div id: ${divId}`);
        divIds.add(divId);
        const sourceType = stableSheetId ? enumAttribute(element, 'sourceType', XLSX_WEB_SOURCE_TYPES) : undefined;
        const sourceRef = getOoxmlAttribute(element, undefined, 'sourceRef');
        const sourceReference = sourceRef === undefined
            ? undefined
            : parseXlsxCellRangeReference(sourceRef).reference;
        if (sourceType === 'range' && sourceReference === undefined) {
            throw new Error(`XLSX range web publish item ${idNumber} requires sourceRef`);
        }
        const sourceObject = getOoxmlAttribute(element, undefined, 'sourceObject');
        if ((sourceType === 'pivotTable' || sourceType === 'query' || sourceType === 'label')
            && (sourceObject === undefined || sourceObject.length === 0)) {
            throw new Error(`XLSX ${sourceType} web publish item ${idNumber} requires source object`);
        }
        const destinationFile = requiredTextAttribute(element, 'destinationFile', 'web publish destination file');
        const title = getOoxmlAttribute(element, undefined, 'title');
        return Object.freeze({
            id: stableSheetId ? `${stableSheetId}:web-publish-item:${idNumber}` : `workbook:web-publish-object:${idNumber}`,
            index,
            idNumber,
            divId,
            ...(sourceType ? { sourceType } : {}),
            ...(sourceReference !== undefined ? { sourceReference } : {}),
            ...(sourceObject !== undefined ? { sourceObject } : {}),
            destinationFile,
            ...(title !== undefined ? { title } : {}),
            autoRepublish: booleanAttribute(element, 'autoRepublish', false),
            publication: 'metadata-only-never-write',
        });
    }));
}
function requiredTextAttribute(element: OoxmlXmlElement, name: string, label: string): string {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined || value.length === 0)
        throw new Error(`XLSX ${label} is required`);
    return value;
}
function requiredUnsignedAttribute(element: OoxmlXmlElement, name: string): number {
    const value = optionalUnsignedAttribute(element, name);
    if (value === undefined)
        throw new Error(`XLSX web publish ${name} is required`);
    return value;
}
function optionalUnsignedAttribute(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^(?:\+?\d+|-0+)$/u.test(raw.trim()))
        throw new Error(`XLSX web publish ${name} must be an unsigned integer`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF) {
        throw new Error(`XLSX web publish ${name} exceeds unsignedInt`);
    }
    return value || 0;
}
function enumAttribute<const T extends string>(element: OoxmlXmlElement, name: string, values: readonly T[]): T {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX web publish source type is required`);
    const value = values.find(item => item === raw);
    if (value === undefined)
        throw new Error(`XLSX web publish source type is invalid: ${raw}`);
    return value;
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX web publish ${name} must be a boolean`);
}
function assertEmpty(element: OoxmlXmlElement, label: string): void {
    if (childOoxmlElements(element).length > 0 || element.children.some((child) => (child.kind === 'text' || child.kind === 'cdata') && child.value.trim().length > 0)) {
        throw new Error(`XLSX ${label} must be empty`);
    }
}

// Update existing records by numeric id. Only the selected attributes change,
// so extension attributes, lexical ids, siblings and relationships survive.
type PublishPatch = {id:number} & Partial<Record<'divId'|'destinationFile'|'sourceObject'|'title'|'sourceType'|'sourceReference',string | null>> & {autoRepublish?:boolean | null};
export function patchWebPublishRecords(container: OoxmlXmlElement | undefined, patches: readonly PublishPatch[] | null, namespace: string, sheetId?: string) {
    if (!container || !isList(patches) || !patches.length)
        throw new TypeError('XLSX publishing changes require existing records');
    const records = new Map(childOoxmlElements(container, namespace, sheetId ? 'webPublishItem' : 'webPublishObject')
        .map(element => [requiredUnsignedAttribute(element, 'id'), element]));
    const seen = new Set<number>();
    for (const patch of patches) {
        const element = records.get(patch?.id);
        if (!element || seen.has(patch.id))
            throw new TypeError('Unknown or duplicate XLSX publishing id: ' + patch?.id);
        seen.add(patch.id);
        for (const [key, value] of Object.entries(patch)) {
            if (key === 'id') continue;
            const allowed = ['divId', 'destinationFile', 'sourceObject', 'title', 'autoRepublish'];
            if (sheetId) allowed.push('sourceType', 'sourceReference');
            if (!allowed.includes(key)) throw new TypeError('Invalid XLSX publishing attribute: ' + key);
            if (value !== null && (key === 'autoRepublish'
                ? typeof value !== 'boolean'
                : typeof value !== 'string' || /[\x00-\x08\x0b\x0c\x0e-\x1f]/u.test(value)))
                throw new TypeError('Invalid XLSX publishing value: ' + key);
            const field = key === 'sourceReference' ? 'sourceRef' : key;
            setOoxmlAttribute(element, ooxmlName('', field, ''), value === null ? undefined
                : typeof value === 'boolean' ? (value ? '1' : '0') : String(value));
        }
    }
    parseXlsxWebPublishItems(container, namespace, sheetId);
}
