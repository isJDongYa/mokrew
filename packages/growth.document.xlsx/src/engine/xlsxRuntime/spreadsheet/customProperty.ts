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
import { itemAt } from '@mokrew/contracts/field-values';
import type { XlsxWorksheetCustomPropertyModel, XlsxWorksheetCustomPropertyParseContext } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph } from '../opc/partTrees.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { ooxmlContentTypeForPart, } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
const MAX_WORKSHEET_CUSTOM_PROPERTIES = 10_000;
const MAX_WORKSHEET_CUSTOM_PROPERTY_BYTES = 64 * 1024 * 1024;
const STANDARD_RELATIONSHIP_PREFIXES = Object.freeze([
    'http://schemas.openxmlformats.org/package/2006/relationships/',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/',
    'http://purl.oclc.org/ooxml/officeDocument/relationships/',
]);
export function parseXlsxWorksheetCustomProperties(entries: OoxmlArchiveEntries, container: OoxmlXmlElement | undefined, context: XlsxWorksheetCustomPropertyParseContext): readonly XlsxWorksheetCustomPropertyModel[] {
    if (!container)
        return Object.freeze([]);
    const elements = childOoxmlElements(container);
    if (elements.length === 0)
        throw new Error('XLSX customProperties must contain at least one customPr');
    if (elements.length > MAX_WORKSHEET_CUSTOM_PROPERTIES) {
        throw new RangeError(`XLSX worksheet custom property count exceeds ${MAX_WORKSHEET_CUSTOM_PROPERTIES}`);
    }
    if (elements.some((element) => element.name.namespaceUri !== context.namespaceUri
        || element.name.localName !== 'customPr')) {
        throw new Error('XLSX customProperties contains an unsupported child; only customPr is allowed');
    }
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === context.worksheetPart)?.relationships ?? [];
    const names = new Set<string>();
    const relationshipIds = new Set<string>();
    const output = elements.map((element, index) => {
        assertCustomPropertyElementIsEmpty(element);
        const name = getOoxmlAttribute(element, undefined, 'name');
        if (name === undefined || name.trim().length === 0) {
            throw new Error(`XLSX custom property name is required at index ${index}`);
        }
        if (names.has(name))
            throw new Error(`Duplicate XLSX custom property name: ${name}`);
        names.add(name);
        const relationshipId = getOoxmlAttribute(element, context.relationshipAttributeNamespace, 'id');
        if (!relationshipId)
            throw new Error(`XLSX custom property relationship id is required: ${name}`);
        if (relationshipIds.has(relationshipId)) {
            throw new Error(`Duplicate XLSX custom property relationship id: ${relationshipId}`);
        }
        relationshipIds.add(relationshipId);
        const relationship = relationships.find(({ id }) => id === relationshipId);
        if (!relationship) {
            throw new Error(`XLSX custom property relationship is missing: ${context.worksheetPart}#${relationshipId}`);
        }
        validateCustomPropertyRelationship(entries, packageModel, relationship, context, name);
        const partPath = relationship.resolvedTarget;
        const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, partPath);
        if (!contentType)
            throw new Error(`XLSX custom property content type is missing: ${partPath}`);
        const bytes = entries.get(partPath);
        if (!bytes) throw new Error('Missing XLSX custom property part');
        if (bytes.byteLength > MAX_WORKSHEET_CUSTOM_PROPERTY_BYTES) {
            throw new RangeError(`XLSX custom property ${name} exceeds ${MAX_WORKSHEET_CUSTOM_PROPERTY_BYTES} bytes`);
        }
        return Object.freeze({
            id: `${context.stableSheetId}:custom-property:${encodeURIComponent(name)}`,
            index,
            name,
            relationshipId,
            partPath,
            contentType,
            byteLength: bytes.byteLength,
            sha256: sha256Hex(bytes),
            // P1 §12.3.5 permits arbitrary data. Classify by the declared
            // media type only; the application payload is never evaluated.
            storage: /(?:\/|\+)xml$/iu.test(itemAt(contentType.split(';', 1), 0).trim()) ? 'opaque-xml' : 'opaque-binary',
            execution: 'inert-never-execute',
        });
    });
    return Object.freeze(output);
}
export function decodeXlsxCustomPropertyBase64(value: string, label: string): Uint8Array {
    if (typeof value !== 'string' || value.length > Math.ceil(MAX_WORKSHEET_CUSTOM_PROPERTY_BYTES / 3) * 4) {
        throw new TypeError(`XLSX custom property ${label} base64 payload is invalid or too large`);
    }
    if (!/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(value)) {
        throw new TypeError(`XLSX custom property ${label} must use canonical base64`);
    }
    const bytes = Buffer.from(value, 'base64');
    if (bytes.toString('base64') !== value || bytes.byteLength > MAX_WORKSHEET_CUSTOM_PROPERTY_BYTES) {
        throw new TypeError(`XLSX custom property ${label} must use canonical base64 within the size limit`);
    }
    return new Uint8Array(bytes);
}
function validateCustomPropertyRelationship(entries: OoxmlArchiveEntries, packageModel: OoxmlPackageModel, relationship: OoxmlPackageRelationship, context: XlsxWorksheetCustomPropertyParseContext, name: string): void {
    const expectedType = `${context.documentRelationshipNamespace}/customProperty`;
    if (relationship.type !== expectedType) {
        throw new Error(`XLSX custom property relationship type is invalid for ${name}: ${relationship.type}`);
    }
    if (relationship.targetMode !== 'Internal') {
        throw new Error(`XLSX custom property relationship must be internal: ${name}`);
    }
    if (/[?#]/u.test(relationship.resolvedTarget) || !entries.has(relationship.resolvedTarget)) {
        throw new Error(`XLSX custom property target is missing or invalid: ${relationship.resolvedTarget}`);
    }
    const outbound = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === relationship.resolvedTarget)?.relationships ?? [];
    const standard = outbound.find(({ type }) => STANDARD_RELATIONSHIP_PREFIXES.some((prefix) => type.startsWith(prefix)));
    if (standard) {
        throw new Error(`XLSX custom property part has a forbidden ECMA standard relationship: ${relationship.resolvedTarget}#${standard.id}`);
    }
}
function assertCustomPropertyElementIsEmpty(element: OoxmlXmlElement): void {
    if (childOoxmlElements(element).length > 0 || element.children.some((child) => (child.kind === 'text' || child.kind === 'cdata') && child.value.trim().length > 0)) {
        throw new Error('XLSX customPr must be empty; its value is stored in the related opaque part');
    }
}
