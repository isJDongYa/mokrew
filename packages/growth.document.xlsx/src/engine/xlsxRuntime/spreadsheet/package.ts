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
import type { XlsxPackageInspection, XlsxSheetKind } from './spreadsheetTypes.js';
import type {
  OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlDocument, OoxmlXmlElement,
  XlsxNamespaceProfile,
} from '@mokrew/document/opc/ooxml/index';
import { readDisplayImages } from '../compatibility/displayImages.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel, resolveOoxmlOfficeDocumentPart, } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { indexedWorksheet } from './gridSource.js';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
// XML 1.0 NameStartChar and NameChar without ':' (xsd:ID).
const nameStart = String.raw`A-Z_a-z\xC0-\xD6\xD8-\xF6\xF8-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD\u{10000}-\u{EFFFF}`;
const relationshipId = new RegExp(`^[${nameStart}][${nameStart}0-9.·\u0300-\u036F\u203F-\u2040-]*$`, 'u');
const TRANSITIONAL_DOCUMENT_RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const STRICT_DOCUMENT_RELATIONSHIPS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const MICROSOFT_OFFICE_RELATIONSHIPS = 'http://schemas.microsoft.com/office/2006/relationships';
const MICROSOFT_EXCEL_NAMESPACE = 'http://schemas.microsoft.com/office/excel/2006/main';
export const XLSX_MACROSHEET_CONTENT_TYPES = Object.freeze({
    local: 'application/vnd.ms-excel.macrosheet+xml',
    international: 'application/vnd.ms-excel.intlmacrosheet+xml',
});
const workbookIdentities = Object.freeze({
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml': 'xlsx',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml': 'xltx',
    'application/vnd.ms-excel.sheet.macroEnabled.main+xml': 'xlsm',
    'application/vnd.ms-excel.template.macroEnabled.main+xml': 'xltm',
    'application/vnd.ms-excel.sheet.binary.macroEnabled.main': 'xlsb',
});
function isWorkbookType(value:string|undefined):value is keyof typeof workbookIdentities {
    return value!==undefined && Object.hasOwn(workbookIdentities,value);
}
const TRANSITIONAL_PROFILE: XlsxNamespaceProfile = Object.freeze({
    conformance: 'transitional',
    spreadsheetml: OOXML_NAMESPACE.spreadsheetml,
    relationshipAttributes: TRANSITIONAL_DOCUMENT_RELATIONSHIPS,
    documentRelationships: TRANSITIONAL_DOCUMENT_RELATIONSHIPS,
    drawingml: OOXML_NAMESPACE.drawingml,
});
const STRICT_PROFILE: XlsxNamespaceProfile = Object.freeze({
    conformance: 'strict',
    spreadsheetml: OOXML_NAMESPACE.strictSpreadsheetml,
    relationshipAttributes: STRICT_DOCUMENT_RELATIONSHIPS,
    documentRelationships: STRICT_DOCUMENT_RELATIONSHIPS,
    drawingml: OOXML_NAMESPACE.strictDrawingml,
});
export function resolveXlsxWorkbookPart(entries: OoxmlArchiveEntries, packageModel?: OoxmlPackageModel): string {
    const model = packageModel ?? parseOoxmlPackageModel(entries, { readXmlPart: (path: string) => inspectXlsxPartTree(entries, path) });
    const part = resolveOoxmlOfficeDocumentPart(entries, {
        label: 'XLSX',
        relationshipTypes: [
            `${TRANSITIONAL_DOCUMENT_RELATIONSHIPS}/officeDocument`,
            `${STRICT_DOCUMENT_RELATIONSHIPS}/officeDocument`,
        ],
        contentTypes: Object.keys(workbookIdentities),
    }, model);
    const type = ooxmlContentTypeForPart(model.contentTypes, part);
    if (isWorkbookType(type) && workbookIdentities[type] === 'xlsb') {
        throw new Error(`此包的工作簿主部件 ${part} 使用 XLSB 二进制格式，请在 Excel 中另存为 XLSX。`);
    }
    return part;
}
export function inspectXlsxPackage(entries: OoxmlArchiveEntries, packageModel?: ReturnType<typeof parseOoxmlPackageModel>, readPart = (path: string) => inspectXlsxPartTree(entries, path)): XlsxPackageInspection {
    packageModel ??= parseOoxmlPackageModel(entries, { readXmlPart: readPart });
    const workbookPart = resolveXlsxWorkbookPart(entries, packageModel);
    for (const set of packageModel.relationshipSets) {
        for (const { id, type } of set.relationships) {
            if (!relationshipId.test(id))
                throw new Error(`Invalid relationship Id ${id} in ${set.relationshipPart}`);
            if (/[\u0000-\u0020<>"{}|\\^`]|%(?![\da-f]{2})/iu.test(type))
                throw new Error(`Invalid relationship Type for ${id} in ${set.relationshipPart}`);
        }
    }
    const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, workbookPart);
    if (!isWorkbookType(contentType)) throw new Error('Missing XLSX workbook content type');
    const identity = workbookIdentities[contentType];
    if (identity==='xlsb') throw new Error('Unsupported XLSB workbook');
    const workbookDocument = readPart(workbookPart);
    const rawWorkbookRoot = documentRoot(workbookDocument, 'workbook', workbookPart);
    const profile = profileForWorkbook(rawWorkbookRoot, workbookPart);
    const declared = getOoxmlAttribute(rawWorkbookRoot, undefined, 'conformance');
    if (declared !== undefined && declared !== profile.conformance)
        throw new Error(`XLSX conformance ${declared} conflicts with ${profile.conformance} namespace in ${workbookPart}`);
    const office = packageModel.relationshipSets.find(set => !set.sourcePart)?.relationships
        .find(rel => [STRICT_DOCUMENT_RELATIONSHIPS, TRANSITIONAL_DOCUMENT_RELATIONSHIPS]
            .some(base => rel.type === base + '/officeDocument'));
    if (office?.type !== profile.documentRelationships + '/officeDocument')
        throw new Error(`XLSX officeDocument relationship does not match ${profile.conformance} workbook in ${workbookPart}`);
    const workbookRoot = documentRoot(processMarkupCompatibility(workbookDocument, SUPPORTED_XLSX_NAMESPACES), 'workbook', workbookPart);
    const relationshipSet = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === workbookPart);
    const relationships = relationshipSet?.relationships ?? [];
    assertRelationshipFamily(relationships, profile);
    const sheets = firstOoxmlElement(workbookRoot, profile.spreadsheetml, 'sheets');
    const sheetParts = childOoxmlElements(sheets ?? workbookRoot, profile.spreadsheetml, 'sheet').map((sheet) => {
        const relationshipId = getOoxmlAttribute(sheet, profile.relationshipAttributes, 'id') ?? '';
        const name = getOoxmlAttribute(sheet, undefined, 'name') ?? '';
        if (!relationshipId || !name)
            throw new Error(`Invalid XLSX workbook sheet declaration in ${workbookPart}`);
        const matches = relationships.filter((candidate) => candidate.id === relationshipId);
        if (matches.length !== 1)
            throw new Error(`XLSX sheet relationship is missing or duplicated: ${name}`);
        const relationship = itemAt(matches, 0);
        const kind = sheetKindForRelationship(relationship.type, profile, name);
        const partPath = requiredInternalPart(entries, relationship, `${kind} ${name}`);
        const grid = kind === 'worksheet' && indexedWorksheet(entries, partPath);
        assertSheetPartRoot(grid ? () => grid.header() : readPart, partPath, kind, profile);
        if (kind !== 'macroSheet') return Object.freeze({ relationshipId, name, kind, partPath });
        const macroLocale = relationship.type.endsWith('/xlIntlMacrosheet') ? 'international' : 'local';
        if (ooxmlContentTypeForPart(packageModel.contentTypes, partPath) !== XLSX_MACROSHEET_CONTENT_TYPES[macroLocale]) {
            throw new Error(`XLSX macro sheet content type does not match its relationship: ${name}`);
        }
        return Object.freeze({ relationshipId, name, kind, partPath, macroLocale });
    });
    const sharedStrings = optionalRelatedPart(entries, readPart, relationships, profile, 'sharedStrings', 'sst', profile.spreadsheetml);
    const styles = optionalRelatedPart(entries, readPart, relationships, profile, 'styles', 'styleSheet', profile.spreadsheetml);
    const theme = optionalRelatedPart(entries, readPart, relationships, profile, 'theme', 'theme', profile.drawingml);
    const calcChain = optionalRelatedPart(entries, readPart, relationships, profile, 'calcChain', 'calcChain', profile.spreadsheetml);
    const metadata = optionalRelatedPart(entries, readPart, relationships, profile, 'sheetMetadata', 'metadata', profile.spreadsheetml);
    const displayImages = readDisplayImages(entries,packageModel,relationships,profile,readPart);
    return Object.freeze({
        profile, identity, contentType, documentProperties: packageModel.properties,
        ...(displayImages && {displayImages}),
        parts: Object.freeze({
            workbook: workbookPart,
            sheets: Object.freeze(sheetParts),
            ...(sharedStrings ? { sharedStrings } : {}),
            ...(styles ? { styles } : {}),
            ...(theme ? { theme } : {}),
            ...(calcChain ? { calcChain } : {}),
            ...(metadata ? { metadata } : {}),
        }),
    });
}
function profileForWorkbook(root: OoxmlXmlElement, workbookPart: string): XlsxNamespaceProfile {
    if (root.name.namespaceUri === OOXML_NAMESPACE.spreadsheetml)
        return TRANSITIONAL_PROFILE;
    if (root.name.namespaceUri === OOXML_NAMESPACE.strictSpreadsheetml)
        return STRICT_PROFILE;
    throw new Error(`Unsupported XLSX workbook namespace in ${workbookPart}: ${root.name.namespaceUri || '<empty>'}`);
}
function assertRelationshipFamily(relationships: readonly OoxmlPackageRelationship[], profile: XlsxNamespaceProfile): void {
    const governedKinds = new Set(['worksheet', 'chartsheet', 'dialogsheet', 'sharedStrings', 'styles', 'theme', 'calcChain', 'sheetMetadata']);
    for (const relationship of relationships) {
        const kind = relationship.type.slice(relationship.type.lastIndexOf('/') + 1);
        // An unknown relationship may legitimately have the same final segment.
        if (!governedKinds.has(kind) || ![STRICT_DOCUMENT_RELATIONSHIPS, TRANSITIONAL_DOCUMENT_RELATIONSHIPS]
            .some(base => relationship.type === base + '/' + kind))
            continue;
        if (!relationship.type.startsWith(`${profile.documentRelationships}/`)) {
            const label = profile.conformance === 'strict' ? 'Strict' : 'Transitional';
            throw new Error(`XLSX relationship namespace does not match the ${label} workbook: ${relationship.type}`);
        }
    }
}
function sheetKindForRelationship(relationshipType: string, profile: XlsxNamespaceProfile, sheetName: string): XlsxSheetKind {
    if (relationshipType === `${profile.documentRelationships}/worksheet`)
        return 'worksheet';
    if (relationshipType === `${profile.documentRelationships}/chartsheet`)
        return 'chartSheet';
    if (relationshipType === `${profile.documentRelationships}/dialogsheet`)
        return 'dialogSheet';
    if (relationshipType === `${MICROSOFT_OFFICE_RELATIONSHIPS}/xlMacrosheet`
        || relationshipType === `${MICROSOFT_OFFICE_RELATIONSHIPS}/xlIntlMacrosheet`)
        return 'macroSheet';
    throw new Error(`Unsupported XLSX sheet relationship type for ${sheetName}: ${relationshipType}`);
}
function assertSheetPartRoot(readPart: (path: string) => OoxmlXmlDocument, partPath: string, kind: XlsxSheetKind, profile: XlsxNamespaceProfile): void {
    if (kind === 'worksheet')
        return assertPartRootNamespace(readPart, partPath, 'worksheet', profile.spreadsheetml);
    if (kind === 'chartSheet')
        return assertPartRootNamespace(readPart, partPath, 'chartsheet', profile.spreadsheetml);
    if (kind === 'macroSheet')
        return assertPartRootNamespace(readPart, partPath, 'macrosheet', MICROSOFT_EXCEL_NAMESPACE);
    const root = documentRoot(readPart(partPath), 'dialogsheet', partPath);
    if (root.name.namespaceUri !== profile.spreadsheetml || (root.name.localName !== 'dialogsheet' && root.name.localName !== 'dialogSheet')) {
        throw new Error(`XLSX dialogsheet namespace or root does not match the workbook in ${partPath}`);
    }
}
function optionalRelatedPart(entries: OoxmlArchiveEntries, readPart: (path: string) => OoxmlXmlDocument, relationships: readonly OoxmlPackageRelationship[], profile: XlsxNamespaceProfile, kind: 'sharedStrings' | 'styles' | 'theme' | 'calcChain' | 'sheetMetadata', rootLocalName: string, rootNamespace: string): string | undefined {
    const matches = relationships.filter(({ type }) => type === `${profile.documentRelationships}/${kind}`);
    if (matches.length > 1)
        throw new Error(`XLSX workbook has multiple ${kind} relationships`);
    const relationship = matches[0];
    if (!relationship)
        return undefined;
    const partPath = requiredInternalPart(entries, relationship, kind);
    assertPartRootNamespace(readPart, partPath, rootLocalName, rootNamespace);
    return partPath;
}
function requiredInternalPart(entries: OoxmlArchiveEntries, relationship: OoxmlPackageRelationship, label: string): string {
    if (relationship.targetMode !== 'Internal')
        throw new Error(`XLSX ${label} relationship must be internal`);
    if (!entries.has(relationship.resolvedTarget)) {
        throw new Error(`XLSX ${label} relationship target is missing: ${relationship.resolvedTarget}`);
    }
    return relationship.resolvedTarget;
}
function assertPartRootNamespace(readPart: (path: string) => OoxmlXmlDocument, partPath: string, localName: string, namespaceUri: string): void {
    const document = readPart(partPath);
    const root = documentRoot(document, localName, partPath);
    const semanticRoot = documentRoot(processMarkupCompatibility(document, SUPPORTED_XLSX_NAMESPACES), localName, partPath);
    if (root.name.namespaceUri !== namespaceUri || semanticRoot.name.namespaceUri !== namespaceUri) {
        throw new Error(`XLSX ${localName} namespace does not match the workbook in ${partPath}`);
    }
}
function documentRoot(document: OoxmlXmlDocument, localName: string, partPath: string): OoxmlXmlElement {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is missing: ${partPath}`);
    }
    return root;
}
