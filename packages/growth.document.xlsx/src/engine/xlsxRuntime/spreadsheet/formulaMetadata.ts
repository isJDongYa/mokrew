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
import type { XlsxDynamicArrayMetadataModel, XlsxPackageInspection } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxMetadataModel } from './metadata.js';
import { ensureXlsxMetadataPart } from './metadataPackage.js';
export const XLSX_DYNAMIC_ARRAY_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
export const XLSX_DYNAMIC_ARRAY_METADATA_NAME = 'XLDAPR';
export const XLSX_DYNAMIC_ARRAY_EXTENSION_URI = '{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}';
// Some spreadsheet applications compares the XLDAPR GUID case-sensitively. Accept
// either spelling on input. Emit its lower-case spelling on authored records.
const dynamicArrayUri = XLSX_DYNAMIC_ARRAY_EXTENSION_URI.toLowerCase();

/** Resolves the Microsoft XLDAPR metadata indirection used by modern spill formulas. */
export function parseXlsxDynamicArrayMetadata(entries: OoxmlArchiveEntries, partPath: string | undefined, spreadsheetNamespace: string, indexBase = 1): ReadonlyMap<number, XlsxDynamicArrayMetadataModel> {
    if (!partPath)
        return new Map<number, XlsxDynamicArrayMetadataModel>();
    const document = processMarkupCompatibility(readXlsxPartTree(entries, partPath), SUPPORTED_XLSX_NAMESPACES);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== spreadsheetNamespace || root.name.localName !== 'metadata') {
        throw new Error(`XLSX metadata root is invalid: ${partPath}`);
    }
    const metadataTypes = firstOoxmlElement(root, spreadsheetNamespace, 'metadataTypes');
    const cellMetadata = firstOoxmlElement(root, spreadsheetNamespace, 'cellMetadata');
    if (!metadataTypes)
        return new Map<number, XlsxDynamicArrayMetadataModel>();
    const types = childOoxmlElements(metadataTypes, spreadsheetNamespace, 'metadataType');
    assertDeclaredCount(metadataTypes, types.length, 'metadataTypes');
    const dynamicTypeIndexes = new Set<number>();
    for (const [index, type] of types.entries()) {
        if (getOoxmlAttribute(type, undefined, 'name') === XLSX_DYNAMIC_ARRAY_METADATA_NAME) {
            dynamicTypeIndexes.add(index + 1);
        }
    }
    if (dynamicTypeIndexes.size === 0)
        return new Map<number, XlsxDynamicArrayMetadataModel>();
    const futureSections = childOoxmlElements(root, spreadsheetNamespace, 'futureMetadata')
        .filter((element) => getOoxmlAttribute(element, undefined, 'name') === XLSX_DYNAMIC_ARRAY_METADATA_NAME);
    if (futureSections.length !== 1)
        throw new Error('XLSX XLDAPR futureMetadata must occur exactly once');
    const futureBlocks = childOoxmlElements(itemAt(futureSections, 0), spreadsheetNamespace, 'bk');
    assertDeclaredCount(itemAt(futureSections, 0), futureBlocks.length, 'XLDAPR futureMetadata');
    const futureRecords = futureBlocks.map((block, index) => parseDynamicArrayRecord(block, index, spreadsheetNamespace));
    if (!cellMetadata) return new Map<number, XlsxDynamicArrayMetadataModel>();
    const blocks = childOoxmlElements(cellMetadata, spreadsheetNamespace, 'bk');
    assertDeclaredCount(cellMetadata, blocks.length, 'cellMetadata');
    const result = new Map<number, XlsxDynamicArrayMetadataModel>();
    for (const [blockIndex, block] of blocks.entries()) {
        for (const record of childOoxmlElements(block, spreadsheetNamespace, 'rc')) {
            const typeIndex = requiredUnsignedAttribute(record, 't', 'metadata record type');
            if (!dynamicTypeIndexes.has(typeIndex))
                continue;
            const futureMetadataIndex = requiredUnsignedAttribute(record, 'v', 'metadata record value');
            const dynamic = futureRecords[futureMetadataIndex];
            if (!dynamic)
                throw new Error(`XLSX XLDAPR metadata index is out of range: ${futureMetadataIndex}`);
            if (!dynamic.enabled)
                continue;
            const cellMetadataIndex = blockIndex + indexBase;
            result.set(cellMetadataIndex, Object.freeze({
                partPath,
                cellMetadataIndex,
                metadataTypeIndex: typeIndex,
                futureMetadataIndex,
                sourceUri: (dynamic as typeof dynamic & { sourceUri: string }).sourceUri,
                collapsed: dynamic.collapsed,
            }));
        }
    }
    return result;
}
export function ensureXlsxDynamicArrayMetadata(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection): XlsxDynamicArrayMetadataModel {
    const indexBase = parseXlsxMetadataModel(entries)?.indexBase ?? (inspection.profile.conformance === 'strict' ? 0 : 1);
    const existing = parseXlsxDynamicArrayMetadata(entries, inspection.parts.metadata, inspection.profile.spreadsheetml, indexBase);
    const reusable = [...existing.values()][0];
    if (reusable) {
        if (needsXlsxDynamicUriEdit(reusable))
            writeXlsxDynamicArrayUris(entries, inspection.profile.spreadsheetml, [reusable]);
        return reusable;
    }
    const partPath = ensureXlsxMetadataPart(entries, inspection, 'formulas', 'rFormulaMetadata');
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'metadata') {
        throw new Error(`XLSX metadata root is invalid: ${partPath}`);
    }
    ensureNamespace(root, 'xda', XLSX_DYNAMIC_ARRAY_NAMESPACE);
    let metadataTypes = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'metadataTypes');
    if (!metadataTypes) {
        metadataTypes = ooxmlElement(ooxmlName(root.name.prefix, 'metadataTypes', inspection.profile.spreadsheetml));
        root.children.splice(firstStandardElementIndex(root, inspection.profile.spreadsheetml), 0, metadataTypes);
    }
    const types = childOoxmlElements(metadataTypes, inspection.profile.spreadsheetml, 'metadataType');
    const matchingTypes = types
        .map((element, index) => ({ element, index }))
        .filter(({ element }) => getOoxmlAttribute(element, undefined, 'name') === XLSX_DYNAMIC_ARRAY_METADATA_NAME);
    if (matchingTypes.length > 1)
        throw new Error('XLSX metadata contains duplicate XLDAPR metadata types');
    let metadataTypeIndex: number;
    if (matchingTypes[0]) {
        metadataTypeIndex = matchingTypes[0].index + 1;
    }
    else {
        metadataTypes.children.push(dynamicMetadataType(root.name.prefix, inspection.profile.spreadsheetml));
        metadataTypeIndex = types.length + 1;
    }
    setOoxmlAttribute(metadataTypes, ooxmlName('', 'count', ''), String(childOoxmlElements(metadataTypes, inspection.profile.spreadsheetml, 'metadataType').length));
    let futureSection = childOoxmlElements(root, inspection.profile.spreadsheetml, 'futureMetadata')
        .find((element) => getOoxmlAttribute(element, undefined, 'name') === XLSX_DYNAMIC_ARRAY_METADATA_NAME);
    if (!futureSection) {
        futureSection = ooxmlElement(ooxmlName(root.name.prefix, 'futureMetadata', inspection.profile.spreadsheetml), [
            { name: ooxmlName('', 'name', ''), value: XLSX_DYNAMIC_ARRAY_METADATA_NAME },
        ]);
        insertBeforeKinds(root, futureSection, inspection.profile.spreadsheetml, new Set(['cellMetadata', 'valueMetadata', 'extLst']));
    }
    let futureBlocks = childOoxmlElements(futureSection, inspection.profile.spreadsheetml, 'bk');
    let futureMetadataIndex = futureBlocks.findIndex((block, index) =>
        parseDynamicArrayRecord(block, index, inspection.profile.spreadsheetml).enabled);
    if (futureMetadataIndex < 0) {
        futureSection.children.push(dynamicFutureBlock(root.name.prefix, inspection.profile.spreadsheetml));
        futureMetadataIndex = futureBlocks.length;
        futureBlocks = childOoxmlElements(futureSection, inspection.profile.spreadsheetml, 'bk');
    }
    setOoxmlAttribute(futureSection, ooxmlName('', 'count', ''), String(futureBlocks.length));
    let cellMetadata = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'cellMetadata');
    if (!cellMetadata) {
        cellMetadata = ooxmlElement(ooxmlName(root.name.prefix, 'cellMetadata', inspection.profile.spreadsheetml));
        insertBeforeKinds(root, cellMetadata, inspection.profile.spreadsheetml, new Set(['valueMetadata', 'extLst']));
    }
    const blocks = childOoxmlElements(cellMetadata, inspection.profile.spreadsheetml, 'bk');
    const record = ooxmlElement(ooxmlName(root.name.prefix, 'rc', inspection.profile.spreadsheetml), [
        { name: ooxmlName('', 't', ''), value: String(metadataTypeIndex) },
        { name: ooxmlName('', 'v', ''), value: String(futureMetadataIndex) },
    ]);
    cellMetadata.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'bk', inspection.profile.spreadsheetml), [], [record]));
    const cellMetadataIndex = blocks.length + indexBase;
    setOoxmlAttribute(cellMetadata, ooxmlName('', 'count', ''), String(blocks.length + 1));
    writeXlsxPartTree(entries, partPath, document);
    return Object.freeze({
        partPath,
        cellMetadataIndex,
        metadataTypeIndex,
        futureMetadataIndex,
        collapsed: false,
    });
}
/** Removes only an engine-generated, dynamic-array-only metadata part after its last formula is gone. */
export function cleanupUnusedXlsxDynamicArrayMetadata(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection): boolean {
    const partPath = inspection.parts.metadata;
    if (!partPath)
        return false;
    const dynamicRecords = parseXlsxDynamicArrayMetadata(entries, partPath, inspection.profile.spreadsheetml, parseXlsxMetadataModel(entries)?.indexBase);
    if (dynamicRecords.size === 0)
        return false;
    for (const sheet of inspection.parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        for (const cell of findOoxmlElements(document, inspection.profile.spreadsheetml, 'c')) {
            const raw = getOoxmlAttribute(cell, undefined, 'cm');
            if (raw !== undefined && /^\d+$/u.test(raw) && dynamicRecords.has(Number(raw)))
                return false;
        }
    }
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || !isDynamicOnlyMetadata(root, inspection.profile.spreadsheetml))
        return false;
    const packageModel = readXlsxPackageGraph(entries);
    const relationshipSet = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === inspection.parts.workbook);
    const relationships = relationshipSet?.relationships.filter(({ type, resolvedTarget, targetMode }) => type === `${inspection.profile.documentRelationships}/sheetMetadata`
        && resolvedTarget === partPath && targetMode === 'Internal') ?? [];
    if (relationships.length !== 1)
        return false;
    const outgoing = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === partPath);
    if (outgoing && outgoing.relationships.length > 0)
        return false;
    updateOoxmlRelationships(entries, inspection.parts.workbook, { removeIds: [itemAt(relationships, 0).id] }, xlsxPartDrafts(entries));
    entries.delete(partPath);
    updateOoxmlContentTypes(entries, {
        overrides: { [partPath]: null },
        cleanupOrphans: true,
        cleanupUnusedDefaults: true,
    }, xlsxPartDrafts(entries));
    return true;
}
function unexpectedDynamicContent(element: OoxmlXmlElement | undefined, attributes: string[]) {
    if (!element) return true;
    return element.attributes.some(({ name }) => name.namespaceUri !== OOXML_NAMESPACE.xmlns &&
        (name.namespaceUri || !attributes.includes(name.localName))) ||
        element.children.some(n => (n.kind === 'text' || n.kind === 'cdata') && n.value.trim());
}
function parseDynamicArrayRecord(block: OoxmlXmlElement, index: number, spreadsheetNamespace: string): Readonly<{ enabled: boolean; collapsed: boolean }> {
    const lists = childOoxmlElements(block, spreadsheetNamespace, 'extLst');
    if (lists.length > 1) throw new Error('Duplicate XLSX XLDAPR extLst');
    const [extensionList] = lists;
    if (!extensionList)
        throw new Error(`XLSX XLDAPR metadata block ${index} is missing extLst`);
    const matching = childOoxmlElements(extensionList, spreadsheetNamespace, 'ext')
        .filter(extension => {
            const expected = getOoxmlAttribute(extension, '', 'uri')?.toUpperCase() === XLSX_DYNAMIC_ARRAY_EXTENSION_URI;
            if (!expected && childOoxmlElements(extension, XLSX_DYNAMIC_ARRAY_NAMESPACE, 'dynamicArrayProperties').length)
                throw new Error('Invalid XLSX XLDAPR extension URI');
            return expected;
        });
    if (matching.length !== 1)
        throw new Error(`XLSX XLDAPR metadata block ${index} must contain one dynamic-array extension`);
    const properties = childOoxmlElements(itemAt(matching, 0), XLSX_DYNAMIC_ARRAY_NAMESPACE, 'dynamicArrayProperties');
    if (properties.length !== 1)
        throw new Error(`XLSX XLDAPR metadata block ${index} must contain dynamicArrayProperties`);
    const element = itemAt(properties,0);
    const extensions = childOoxmlElements(element);
    if (childOoxmlElements(itemAt(matching, 0)).length !== 1 ||
        unexpectedDynamicContent(element, ['fDynamic', 'fCollapsed']) ||
        extensions.length > 1 || extensions.some(list => list.name.namespaceUri !== XLSX_DYNAMIC_ARRAY_NAMESPACE ||
            list.name.localName !== 'extLst' || unexpectedDynamicContent(list, []) ||
            childOoxmlElements(list).some(ext => ext.name.namespaceUri !== spreadsheetNamespace ||
                ext.name.localName !== 'ext' || unexpectedDynamicContent(ext, ['uri']) ||
                childOoxmlElements(ext).length !== 1)))
        throw new Error('Invalid XLSX XLDAPR dynamicArrayProperties content');
    const enabled = optionalBooleanAttribute(element, 'fDynamic') ?? false;
    const collapsed = optionalBooleanAttribute(properties[0], 'fCollapsed') ?? false;
    if (collapsed)
        throw new Error('XLSX dynamic-array fCollapsed must be false');
    return Object.freeze({ enabled, collapsed, sourceUri: getOoxmlAttribute(matching[0], undefined, 'uri') });
}
export function needsXlsxDynamicUriEdit(metadata: XlsxDynamicArrayMetadataModel) {
    return metadata?.sourceUri !== undefined && metadata.sourceUri !== dynamicArrayUri;
}

// Limit changes to the specific XLDAPR blocks used by edited anchors. In
// particular, leave extension payloads in foreign namespaces alone.
export function writeXlsxDynamicArrayUris(entries: OoxmlArchiveEntries, namespace: string, records: XlsxDynamicArrayMetadataModel[]) {
    if (!records.length) return;
    const path = itemAt(records, 0).partPath;
    if (!entries.has(path)) return; // a later edit removed the last array
    const document = readXlsxPartTree(entries, path);
    const root = document.children.find(node => node.kind === 'element');
    if (!root) return;
    const future = childOoxmlElements(root, namespace, 'futureMetadata')
        .find(element => getOoxmlAttribute(element, undefined, 'name') === XLSX_DYNAMIC_ARRAY_METADATA_NAME);
    if (!future) return;
    const blocks = childOoxmlElements(future, namespace, 'bk');
    let changed = false;
    for (const index of new Set(records.map(record => record.futureMetadataIndex))) {
        const list = blocks[index] && firstOoxmlElement(blocks[index], namespace, 'extLst');
        if (!list) continue;
        for (const ext of childOoxmlElements(list, namespace, 'ext')) {
            const uri = getOoxmlAttribute(ext, undefined, 'uri');
            if (uri === dynamicArrayUri || uri?.toLowerCase() !== dynamicArrayUri
                || !firstOoxmlElement(ext, XLSX_DYNAMIC_ARRAY_NAMESPACE, 'dynamicArrayProperties')) continue;
            setOoxmlAttribute(ext, ooxmlName('', 'uri', ''), dynamicArrayUri);
            changed = true;
        }
    }
    if (changed) writeXlsxPartTree(entries as Map<string, Uint8Array>, path, document);
}

function isDynamicOnlyMetadata(root: OoxmlXmlElement, namespaceUri: string): boolean {
    const direct = childOoxmlElements(root);
    if (direct.length !== 3 || direct.some(({ name }) => name.namespaceUri !== namespaceUri))
        return false;
    const metadataTypes = direct.find(({ name }) => name.localName === 'metadataTypes');
    const future = direct.find(({ name }) => name.localName === 'futureMetadata');
    const cellMetadata = direct.find(({ name }) => name.localName === 'cellMetadata');
    if (!metadataTypes || !future || !cellMetadata)
        return false;
    const types = childOoxmlElements(metadataTypes);
    if (types.length !== 1 || itemAt(types, 0).name.namespaceUri !== namespaceUri
        || itemAt(types, 0).name.localName !== 'metadataType'
        || getOoxmlAttribute(types[0], undefined, 'name') !== XLSX_DYNAMIC_ARRAY_METADATA_NAME
        || childOoxmlElements(itemAt(types, 0)).length > 0)
        return false;
    if (getOoxmlAttribute(future, undefined, 'name') !== XLSX_DYNAMIC_ARRAY_METADATA_NAME)
        return false;
    const futureBlocks = childOoxmlElements(future);
    if (futureBlocks.length < 1 || futureBlocks.some((block) => {
        if (block.name.namespaceUri !== namespaceUri || block.name.localName !== 'bk')
            return true;
        const lists = childOoxmlElements(block);
        if (lists.length !== 1 || itemAt(lists, 0).name.namespaceUri !== namespaceUri || itemAt(lists, 0).name.localName !== 'extLst')
            return true;
        const extensions = childOoxmlElements(itemAt(lists, 0));
        if (extensions.length !== 1 || itemAt(extensions, 0).name.namespaceUri !== namespaceUri || itemAt(extensions, 0).name.localName !== 'ext')
            return true;
        const properties = childOoxmlElements(itemAt(extensions, 0));
        return properties.length !== 1
            || childOoxmlElements(itemAt(properties, 0)).length !== 0
            || itemAt(properties, 0).name.namespaceUri !== XLSX_DYNAMIC_ARRAY_NAMESPACE
            || itemAt(properties, 0).name.localName !== 'dynamicArrayProperties';
    }))
        return false;
    const metadataBlocks = childOoxmlElements(cellMetadata);
    return metadataBlocks.length >= 1 && metadataBlocks.every((block) => {
        if (block.name.namespaceUri !== namespaceUri || block.name.localName !== 'bk')
            return false;
        const records = childOoxmlElements(block);
        return records.length >= 1 && records.every((record) => record.name.namespaceUri === namespaceUri && record.name.localName === 'rc'
            && getOoxmlAttribute(record, undefined, 't') === '1'
            && childOoxmlElements(record).length === 0);
    });
}
function dynamicMetadataType(prefix: string, namespaceUri: string): OoxmlXmlElement {
    const truthy = ['copy', 'pasteAll', 'pasteValues', 'merge', 'splitFirst', 'rowColShift',
        'clearFormats', 'clearComments', 'assign', 'coerce', 'cellMeta'];
    return ooxmlElement(ooxmlName(prefix, 'metadataType', namespaceUri), [
        { name: ooxmlName('', 'name', ''), value: XLSX_DYNAMIC_ARRAY_METADATA_NAME },
        { name: ooxmlName('', 'minSupportedVersion', ''), value: '120000' },
        ...truthy.map((name) => ({ name: ooxmlName('', name, ''), value: '1' })),
    ]);
}
function dynamicFutureBlock(prefix: string, namespaceUri: string): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, 'bk', namespaceUri), [], [
        ooxmlElement(ooxmlName(prefix, 'extLst', namespaceUri), [], [
            ooxmlElement(ooxmlName(prefix, 'ext', namespaceUri), [
                { name: ooxmlName('', 'uri', ''), value: dynamicArrayUri },
            ], [
                ooxmlElement(ooxmlName('xda', 'dynamicArrayProperties', XLSX_DYNAMIC_ARRAY_NAMESPACE), [
                    { name: ooxmlName('', 'fDynamic', ''), value: '1' },
                    { name: ooxmlName('', 'fCollapsed', ''), value: '0' },
                ]),
            ]),
        ]),
    ]);
}
function ensureNamespace(root: OoxmlXmlElement, prefix: string, namespaceUri: string): void {
    const existing = root.attributes.find(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.localName === prefix);
    if (existing && existing.value !== namespaceUri)
        throw new Error(`XLSX metadata namespace prefix ${prefix} is already assigned`);
    if (!existing)
        root.attributes.push({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: namespaceUri });
}
function firstStandardElementIndex(root: OoxmlXmlElement, namespaceUri: string): number {
    const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri);
    return index < 0 ? root.children.length : index;
}
function insertBeforeKinds(root: OoxmlXmlElement, element: OoxmlXmlElement, namespaceUri: string, kinds: ReadonlySet<string>): void {
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && kinds.has(node.name.localName));
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
function assertDeclaredCount(element: OoxmlXmlElement, actual: number, label: string): void {
    const raw = getOoxmlAttribute(element, undefined, 'count');
    if (raw === undefined)
        return;
    const declared = unsignedInteger(raw, `${label} count`);
    if (declared !== actual)
        throw new Error(`XLSX ${label} count ${declared} does not match ${actual}`);
}
function requiredUnsignedAttribute(element: OoxmlXmlElement, name: string, label: string): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX ${label} is required`);
    return unsignedInteger(raw, label);
}
function unsignedInteger(raw: string, label: string): number {
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX ${label} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${label} is out of range: ${raw}`);
    return value;
}
function optionalBooleanAttribute(element: OoxmlXmlElement | undefined, name: string): boolean | undefined {
    const raw = getOoxmlAttribute(element, '', name)?.trim();
    if (raw === undefined)
        return undefined;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX ${name} must be a boolean: ${raw}`);
}
