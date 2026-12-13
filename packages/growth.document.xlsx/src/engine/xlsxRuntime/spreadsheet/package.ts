// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/package.mjs
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel, resolveOoxmlOfficeDocumentPart, } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { indexedGrid } from './gridSource.js';
import { inspectXlsxPartTree, xlsxXmlPartReader } from '../opc/partTrees.js';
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
const TRANSITIONAL_PROFILE = Object.freeze({
    conformance: 'transitional',
    spreadsheetml: OOXML_NAMESPACE.spreadsheetml,
    relationshipAttributes: TRANSITIONAL_DOCUMENT_RELATIONSHIPS,
    documentRelationships: TRANSITIONAL_DOCUMENT_RELATIONSHIPS,
    drawingml: OOXML_NAMESPACE.drawingml,
});
const STRICT_PROFILE = Object.freeze({
    conformance: 'strict',
    spreadsheetml: OOXML_NAMESPACE.strictSpreadsheetml,
    relationshipAttributes: STRICT_DOCUMENT_RELATIONSHIPS,
    documentRelationships: STRICT_DOCUMENT_RELATIONSHIPS,
    drawingml: OOXML_NAMESPACE.strictDrawingml,
});
export function resolveXlsxWorkbookPart(entries, packageModel) {
    const model = packageModel ?? parseOoxmlPackageModel(entries, { readXmlPart: path => inspectXlsxPartTree(entries, path) });
    const part = resolveOoxmlOfficeDocumentPart(entries, {
        label: 'XLSX',
        relationshipTypes: [
            `${TRANSITIONAL_DOCUMENT_RELATIONSHIPS}/officeDocument`,
            `${STRICT_DOCUMENT_RELATIONSHIPS}/officeDocument`,
        ],
        contentTypes: Object.keys(workbookIdentities),
    }, model);
    if (workbookIdentities[ooxmlContentTypeForPart(model.contentTypes, part)] === 'xlsb') {
        throw new Error(`此包的工作簿主部件 ${part} 使用 XLSB 二进制格式，请在 Excel 中另存为 XLSX。`);
    }
    return part;
}
export function inspectXlsxPackage(entries, packageModel?: ReturnType<typeof parseOoxmlPackageModel>, readPart = path => inspectXlsxPartTree(entries, path)) {
    packageModel ??= parseOoxmlPackageModel(entries, { readXmlPart: readPart });
    const workbookPart = resolveXlsxWorkbookPart(entries, packageModel);
    const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, workbookPart);
    const identity = workbookIdentities[contentType];
    const workbookDocument = readPart(workbookPart);
    const rawWorkbookRoot = documentRoot(workbookDocument, 'workbook', workbookPart);
    const profile = profileForWorkbook(rawWorkbookRoot, workbookPart);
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
        const relationship = matches[0];
        const kind = sheetKindForRelationship(relationship.type, profile, name);
        const partPath = requiredInternalPart(entries, relationship, `${kind} ${name}`);
        const grid = kind === 'worksheet' && !entries[xlsxXmlPartReader]?.(partPath) && indexedGrid(entries.get(partPath));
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
    return Object.freeze({
        profile, identity, contentType, documentProperties: packageModel.properties,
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
function profileForWorkbook(root, workbookPart) {
    if (root.name.namespaceUri === OOXML_NAMESPACE.spreadsheetml)
        return TRANSITIONAL_PROFILE;
    if (root.name.namespaceUri === OOXML_NAMESPACE.strictSpreadsheetml)
        return STRICT_PROFILE;
    throw new Error(`Unsupported XLSX workbook namespace in ${workbookPart}: ${root.name.namespaceUri || '<empty>'}`);
}
function assertRelationshipFamily(relationships, profile) {
    const governedKinds = new Set(['worksheet', 'chartsheet', 'dialogsheet', 'sharedStrings', 'styles', 'theme', 'calcChain', 'sheetMetadata']);
    for (const relationship of relationships) {
        const kind = relationship.type.slice(relationship.type.lastIndexOf('/') + 1);
        if (!governedKinds.has(kind))
            continue;
        if (!relationship.type.startsWith(`${profile.documentRelationships}/`)) {
            const label = profile.conformance === 'strict' ? 'Strict' : 'Transitional';
            throw new Error(`XLSX relationship namespace does not match the ${label} workbook: ${relationship.type}`);
        }
    }
}
function sheetKindForRelationship(relationshipType, profile, sheetName) {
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
function assertSheetPartRoot(readPart, partPath, kind, profile) {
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
function optionalRelatedPart(entries, readPart, relationships, profile, kind, rootLocalName, rootNamespace) {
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
function requiredInternalPart(entries, relationship, label) {
    if (relationship.targetMode !== 'Internal')
        throw new Error(`XLSX ${label} relationship must be internal`);
    if (!entries.has(relationship.resolvedTarget)) {
        throw new Error(`XLSX ${label} relationship target is missing: ${relationship.resolvedTarget}`);
    }
    return relationship.resolvedTarget;
}
function assertPartRootNamespace(readPart, partPath, localName, namespaceUri) {
    const document = readPart(partPath);
    const root = documentRoot(document, localName, partPath);
    const semanticRoot = documentRoot(processMarkupCompatibility(document, SUPPORTED_XLSX_NAMESPACES), localName, partPath);
    if (root.name.namespaceUri !== namespaceUri || semanticRoot.name.namespaceUri !== namespaceUri) {
        throw new Error(`XLSX ${localName} namespace does not match the workbook in ${partPath}`);
    }
}
function documentRoot(document, localName, partPath) {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is missing: ${partPath}`);
    }
    return root;
}
