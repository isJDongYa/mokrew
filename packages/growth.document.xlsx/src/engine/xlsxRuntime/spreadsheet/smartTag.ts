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
import type { XlsxCellSmartTagModel, XlsxCellSmartTagsModel, XlsxSmartTagPropertiesModel, XlsxSmartTagTypeModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
const MAX_SMART_TAG_TYPES = 100_000;
const MAX_CELL_SMART_TAG_COLLECTIONS = 1_000_000;
const MAX_SMART_TAGS_PER_CELL = 10_000;
const MAX_PROPERTIES_PER_SMART_TAG = 10_000;
export function parseXlsxSmartTagProperties(element: OoxmlXmlElement | undefined): XlsxSmartTagPropertiesModel | undefined {
    if (!element)
        return undefined;
    assertNoElementOrTextChildren(element, 'smartTagPr');
    return Object.freeze({
        embed: booleanAttribute(element, 'embed', false),
        show: enumAttribute(element, 'show', ['all', 'none', 'noIndicator'], 'all'),
    });
}
export function parseXlsxSmartTagTypes(container: OoxmlXmlElement | undefined, namespaceUri: string): readonly XlsxSmartTagTypeModel[] {
    if (!container)
        return Object.freeze([]);
    const elements = childOoxmlElements(container);
    if (elements.length > MAX_SMART_TAG_TYPES) {
        throw new RangeError(`XLSX smart tag type count exceeds ${MAX_SMART_TAG_TYPES}`);
    }
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri
        || element.name.localName !== 'smartTagType')) {
        throw new Error('XLSX smartTagTypes contains an unsupported child; only smartTagType is allowed');
    }
    return Object.freeze(elements.map((element, index) => {
        assertNoElementOrTextChildren(element, 'smartTagType');
        const namespace = getOoxmlAttribute(element, undefined, 'namespaceUri');
        const name = getOoxmlAttribute(element, undefined, 'name');
        const url = getOoxmlAttribute(element, undefined, 'url');
        return Object.freeze({
            id: `workbook:smart-tag-type:${index}`,
            index,
            ...(namespace !== undefined ? { namespaceUri: namespace } : {}),
            ...(name !== undefined ? { name } : {}),
            ...(url !== undefined ? { url } : {}),
            activation: 'inert-never-invoke-provider',
        });
    }));
}
export function parseXlsxCellSmartTags(container: OoxmlXmlElement | undefined, namespaceUri: string, stableSheetId: string, typeRegistry: readonly XlsxSmartTagTypeModel[]): readonly XlsxCellSmartTagsModel[] {
    if (!container)
        return Object.freeze([]);
    const collections = childOoxmlElements(container);
    if (collections.length === 0)
        throw new Error('XLSX smartTags must contain at least one cellSmartTags');
    if (collections.length > MAX_CELL_SMART_TAG_COLLECTIONS) {
        throw new RangeError(`XLSX cell smart tag collection count exceeds ${MAX_CELL_SMART_TAG_COLLECTIONS}`);
    }
    if (collections.some((element) => element.name.namespaceUri !== namespaceUri
        || element.name.localName !== 'cellSmartTags')) {
        throw new Error('XLSX smartTags contains an unsupported child; only cellSmartTags is allowed');
    }
    const references = new Set<string>();
    return Object.freeze(collections.map((collection) => {
        const rawReference = getOoxmlAttribute(collection, undefined, 'r');
        if (!rawReference)
            throw new Error('XLSX cell smart tag reference is required');
        const reference = formatXlsxCellReference(parseXlsxCellReference(rawReference));
        if (references.has(reference))
            throw new Error(`Duplicate XLSX cell smart tag reference: ${reference}`);
        references.add(reference);
        const elements = childOoxmlElements(collection);
        if (elements.length === 0)
            throw new Error(`XLSX cellSmartTags ${reference} must contain at least one cellSmartTag`);
        if (elements.length > MAX_SMART_TAGS_PER_CELL) {
            throw new RangeError(`XLSX smart tag count for ${reference} exceeds ${MAX_SMART_TAGS_PER_CELL}`);
        }
        if (elements.some((element) => element.name.namespaceUri !== namespaceUri
            || element.name.localName !== 'cellSmartTag')) {
            throw new Error(`XLSX cellSmartTags ${reference} contains an unsupported child`);
        }
        const id = `${stableSheetId}:smart-tags:${reference}`;
        const tags = elements.map((element, index) => parseCellSmartTag(element, namespaceUri, id, index, typeRegistry));
        return Object.freeze({ id, reference, tags: Object.freeze(tags) });
    }));
}
function parseCellSmartTag(element: OoxmlXmlElement, namespaceUri: string, collectionId: string, index: number, typeRegistry: readonly XlsxSmartTagTypeModel[]): XlsxCellSmartTagModel {
    const typeIndex = requiredUnsignedAttribute(element, 'type');
    const type = typeRegistry[typeIndex];
    if (!type)
        throw new Error(`XLSX cell smart tag type index ${typeIndex} is absent from the workbook registry`);
    const properties = childOoxmlElements(element);
    if (properties.length > MAX_PROPERTIES_PER_SMART_TAG) {
        throw new RangeError(`XLSX smart tag property count exceeds ${MAX_PROPERTIES_PER_SMART_TAG}`);
    }
    if (properties.some((property) => property.name.namespaceUri !== namespaceUri
        || property.name.localName !== 'cellSmartTagPr')) {
        throw new Error('XLSX cellSmartTag contains an unsupported child; only cellSmartTagPr is allowed');
    }
    const keys = new Set<string>();
    const parsedProperties = properties.map((property) => {
        assertNoElementOrTextChildren(property, 'cellSmartTagPr');
        const key = getOoxmlAttribute(property, undefined, 'key');
        const value = getOoxmlAttribute(property, undefined, 'val');
        if (key === undefined)
            throw new Error('XLSX smart tag property key is required');
        if (value === undefined)
            throw new Error(`XLSX smart tag property value is required: ${key}`);
        if (keys.has(key))
            throw new Error(`Duplicate XLSX smart tag property key: ${key}`);
        keys.add(key);
        return Object.freeze({ key, value });
    });
    return Object.freeze({
        id: `${collectionId}:tag:${index}`,
        index,
        typeIndex,
        typeId: type.id,
        deleted: booleanAttribute(element, 'deleted', false),
        xmlBased: booleanAttribute(element, 'xmlBased', false),
        properties: Object.freeze(parsedProperties),
    });
}
function requiredUnsignedAttribute(element: OoxmlXmlElement, name: string): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX smart tag ${name} is required`);
    if (!/^(?:\+?\d+|-0+)$/u.test(raw.trim()))
        throw new Error(`XLSX smart tag ${name} must be an unsigned integer`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF) {
        throw new Error(`XLSX smart tag ${name} exceeds unsignedInt`);
    }
    return value || 0;
}
function booleanAttribute(element: OoxmlXmlElement, name: string, defaultValue: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return defaultValue;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX smart tag ${name} must be a boolean`);
}
function enumAttribute<const T extends string>(element: OoxmlXmlElement, name: string, values: readonly T[], defaultValue: T): T {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return defaultValue;
    const value = values.find(item => item === raw);
    if (value === undefined)
        throw new Error(`XLSX smart tag ${name} is invalid: ${raw}`);
    return value;
}
function assertNoElementOrTextChildren(element: OoxmlXmlElement, label: string): void {
    if (childOoxmlElements(element).length > 0 || element.children.some((child) => (child.kind === 'text' || child.kind === 'cdata') && child.value.trim().length > 0)) {
        throw new Error(`XLSX ${label} must be empty`);
    }
}
