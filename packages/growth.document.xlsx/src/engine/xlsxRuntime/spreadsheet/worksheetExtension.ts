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
import type { KnownWorksheetExtension, XlsxWorksheetExtensionModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { worksheetWebBindings,webBindingUri,x15Namespace } from './worksheetWebExtensions.js';
import { ids as x14ReviewUris } from './worksheetReviewExtensions.js';
import { ruleExtensionDetails } from './worksheetRuleExtensions.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
export const XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE = x15Namespace;
const KNOWN_WORKSHEET_EXTENSIONS: readonly KnownWorksheetExtension[] = Object.freeze([
    known('{78C0D931-6437-407D-A8EE-F0AAD7539E65}', 'conditionalFormattings', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}', 'dataValidations', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{05C60535-1F16-4FD2-B633-F4F36F0B64E0}', 'sparklineGroups', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known('{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}', 'slicerList', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known(x14ReviewUris.protectedRanges, 'protectedRanges', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known(x14ReviewUris.ignoredErrors, 'ignoredErrors', 2010, XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE, 'semantic-edit'),
    known(webBindingUri, 'webExtensions', 2013, XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE, 'blocked-never-execute'),
    known('{7E03D99C-DC04-49D9-9315-930204A7B6E9}', 'timelineRefs', 2013, XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE, 'semantic-edit'),
]);
const KNOWN_BY_URI = new Map(KNOWN_WORKSHEET_EXTENSIONS.map((definition) => [
    definition.uri.toUpperCase(), definition,
]));
export function parseXlsxWorksheetExtensions(worksheetRoot: OoxmlXmlElement, spreadsheetNamespace: string, stableSheetId: string, context: Parameters<typeof worksheetWebBindings>[2]): readonly XlsxWorksheetExtensionModel[] {
    const extensionList = firstOoxmlElement(worksheetRoot, spreadsheetNamespace, 'extLst');
    if (!extensionList)
        return Object.freeze([]);
    const extensionElements = childOoxmlElements(extensionList);
    if (extensionElements.some((element) => element.name.namespaceUri !== spreadsheetNamespace || element.name.localName !== 'ext')) {
        throw new Error('XLSX worksheet extLst contains an unsupported child');
    }
    const knownUris = new Set<string>();
    const identities = new Set<string>();
    return Object.freeze(extensionElements.map((element, index) => {
        // CT_Extension.uri is an optional xsd:token. Different unknown
        // records may share a token and the token itself can be numeric.
        const uri = getOoxmlAttribute(element, '', 'uri')?.replace(/[\t\r\n ]+/gu, ' ').replace(/^ | $/gu, '');
        const base = `${stableSheetId}:extension:${encodeURIComponent(uri ?? String(index))}`;
        const id = identities.has(base) ? base + ':' + index : base;
        identities.add(id);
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
        const payload = itemAt(payloads, 0);
        if (knownDefinition && (payload.name.namespaceUri !== knownDefinition.namespaceUri
            || payload.name.localName !== knownDefinition.localName)) {
            throw new Error(`XLSX worksheet extension ${knownDefinition.uri} payload must be ${knownDefinition.localName} in namespace ${knownDefinition.namespaceUri}`);
        }
        const review=payload.name.namespaceUri===XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE && Object.hasOwn(x14ReviewUris,payload.name.localName);
        if(review && uri?.toUpperCase()!==x14ReviewUris[payload.name.localName as keyof typeof x14ReviewUris])
            throw new Error('XLSX worksheet extension URI does not match '+payload.name.localName);
        const details=review ? {recordCount:childOoxmlElements(payload).filter(child=>child.name.localName!=='extLst').length}
            : payload.name.namespaceUri===x15Namespace && payload.name.localName==='webExtensions'
            ? worksheetWebBindings(payload,uri,context)
            : ruleExtensionDetails(worksheetRoot,payload,uri,!knownDefinition);
        return Object.freeze({
            id,
            index,
            kind: knownDefinition?.kind ?? 'unknown',
            ...(uri !== undefined ? { uri } : {}),
            ...(knownDefinition ? { generation: knownDefinition.generation } : {}),
            payload: Object.freeze({
                ...(payload.name.namespaceUri ? { namespaceUri: payload.name.namespaceUri } : {}),
                localName: payload.name.localName,
            }),
            policy: knownDefinition?.policy ?? 'preserve-inert',
            ...(details??{}),
        });
    }));
}
function known(uri: string, kind: KnownWorksheetExtension['kind'], generation: number, namespaceUri: string, policy: KnownWorksheetExtension['policy']): KnownWorksheetExtension {
    return Object.freeze({ uri, kind, generation, namespaceUri, localName: kind, policy });
}
