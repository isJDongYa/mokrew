// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/worksheetExtension.mjs
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
export const XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const KNOWN_WORKSHEET_EXTENSIONS = Object.freeze([
    known('{78C0D931-6437-407D-A8EE-F0AAD7539E65}', 'conditionalFormattings', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}', 'dataValidations', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{05C60535-1F16-4FD2-B633-F4F36F0B64E0}', 'sparklineGroups', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}', 'slicerList', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{FC87AEE6-9EDD-4A0A-B7FB-166176984837}', 'protectedRanges', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{01252117-D84E-4E92-8308-4BE1C098FCBB}', 'ignoredErrors', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{F7C9EE02-42E1-4005-9D12-6889AFFD525C}', 'webExtensions', 2013, XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE, 'blocked-never-execute'),
    known('{7E03D99C-DC04-49D9-9315-930204A7B6E9}', 'timelineRefs', 2013, XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE, 'semantic-edit'),
]);
const KNOWN_BY_URI = new Map(KNOWN_WORKSHEET_EXTENSIONS.map((definition) => [
    definition.uri.toUpperCase(), definition,
]));
export function parseXlsxWorksheetExtensions(worksheetRoot, spreadsheetNamespace, stableSheetId) {
    const extensionList = firstOoxmlElement(worksheetRoot, spreadsheetNamespace, 'extLst');
    if (!extensionList)
        return Object.freeze([]);
    const extensionElements = childOoxmlElements(extensionList);
    if (extensionElements.some((element) => element.name.namespaceUri !== spreadsheetNamespace || element.name.localName !== 'ext')) {
        throw new Error('XLSX worksheet extLst contains an unsupported child');
    }
    const knownUris = new Set();
    return Object.freeze(extensionElements.map((element, index) => {
        const uri = getOoxmlAttribute(element, undefined, 'uri');
        const knownDefinition = uri === undefined ? undefined : KNOWN_BY_URI.get(uri.toUpperCase());
        if (knownDefinition) {
            if (knownUris.has(knownDefinition.uri)) {
                throw new Error(`Duplicate XLSX worksheet extension URI: ${knownDefinition.uri}`);
            }
            knownUris.add(knownDefinition.uri);
        }
        const payloads = childOoxmlElements(element);
        if (payloads.length !== 1) {
            throw new Error(`XLSX worksheet extension ${uri ?? index} requires exactly one payload child`);
        }
        const payload = payloads[0];
        if (knownDefinition && (payload.name.namespaceUri !== knownDefinition.namespaceUri
            || payload.name.localName !== knownDefinition.localName)) {
            throw new Error(`XLSX worksheet extension ${knownDefinition.uri} payload must be ${knownDefinition.localName} in namespace ${knownDefinition.namespaceUri}`);
        }
        return Object.freeze({
            id: `${stableSheetId}:extension:${encodeURIComponent(uri ?? String(index))}`,
            index,
            kind: knownDefinition?.kind ?? 'unknown',
            ...(uri !== undefined ? { uri } : {}),
            ...(knownDefinition ? { generation: knownDefinition.generation } : {}),
            payload: Object.freeze({
                ...(payload.name.namespaceUri ? { namespaceUri: payload.name.namespaceUri } : {}),
                localName: payload.name.localName,
            }),
            policy: knownDefinition?.policy ?? 'preserve-inert',
        });
    }));
}
function known(uri, kind, generation, namespaceUri, policy) {
    return Object.freeze({ uri, kind, generation, namespaceUri, localName: kind, policy });
}
