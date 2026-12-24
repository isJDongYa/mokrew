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
import type {
  OoxmlContentTypesModel, OoxmlCustomProperty, OoxmlEntrySource, OoxmlOfficeDocumentPartExpectation,
  OoxmlPackageModel, OoxmlPackageModelLimits, OoxmlPackageRelationship, OoxmlPackageRelationshipSet,
  OoxmlPropertyValue, OoxmlXmlDocument, OoxmlXmlElement, ResolvedOoxmlPackageModelLimits,
} from './types.js';
import { packItemKey, packPartKey, resolvePackTarget, parsePackIri as parsePresentationPackIri } from '../opc/packIri.js';
import { SaxesParser } from 'saxes';
import * as path from 'node:path';
import { parsePackIri, resolveOoxmlInternalRelationshipTarget } from './packIri.js';
export { composePackIri, parsePackIri, equivalentPackIris, resolvePackReference, resolveOoxmlInternalRelationshipTarget } from './packIri.js';
import { createOoxmlPartLookup, opcPartComparisonKey, readArchiveText, readOoxmlArchive, ooxmlResourceStatus } from '../opc/package.js';
import { normalizePartPath } from '../projection/pathUtils.js';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from './xmlAst.js';
import { OOXML_NAMESPACE } from './namespaces.js';
import { readOoxmlPackageProperties } from './propertyValues.js';
export function discoverOoxmlDigitalSignatureParts(entries: OoxmlEntrySource, { packIri = false } = {}): readonly string[] {
    const resolvePart = createOoxmlPartLookup(entries, packIri ? packItemKey : opcPartComparisonKey);
    const relationshipSets = [...entries.keys()]
        .filter(isRelationshipPart)
        .sort((left, right) => left === '_rels/.rels' ? -1 : right === '_rels/.rels' ? 1 : left.localeCompare(right))
        .map((relationshipPart) => parseRelationshipSet(entries, relationshipPart, resolvePart, undefined, packIri));
    return relatedParts(entries, relationshipSets, ({ type }) => type === 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature');
}
const DEFAULT_PACKAGE_MODEL_LIMITS: Readonly<ResolvedOoxmlPackageModelLimits> = Object.freeze({
    maxRelationshipParts: 20_000,
    maxRelationshipsPerPart: 1_000_000,
    maxTotalRelationships: 4_000_000,
    maxContentTypeDefaults: 100_000,
    maxContentTypeOverrides: 1_000_000,
});
const properties = {
    core: [
        'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
    ],
    extended: [
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
        'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties',
        'http://purl.oclc.org/ooxml/officeDocument/relationships/extended-properties',
    ],
    custom: [
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
        'http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties',
        'http://purl.oclc.org/ooxml/officeDocument/relationships/custom-properties',
    ],
};
const managedMetadata = new Set<string>([
    ...properties.core, ...properties.extended, ...properties.custom,
    OOXML_NAMESPACE.relationships + '/metadata/thumbnail',
    OOXML_NAMESPACE.strictRelationshipAttributes + '/metadata/thumbnail',
    OOXML_NAMESPACE.relationships + '/digital-signature/origin',
]);
export function parseOoxmlPackageModel(entries: OoxmlEntrySource, limits: OoxmlPackageModelLimits = {}): OoxmlPackageModel {
    const steps = parseOoxmlPackageModelSteps(entries, limits);
    for (;;) {
        const step = steps.next();
        if (step.done) return step.value;
    }
}

// A relationship part is an independent XML document. Allow a cancellable
// reader to return to its event loop without exposing a partial graph.
export function* parseOoxmlPackageModelSteps(entries: OoxmlEntrySource, limits: OoxmlPackageModelLimits = {}) {
    const budget = packageModelBudget(limits);
    const packIri = limits.packIri === true;
    const resolvePart = createOoxmlPartLookup(entries, packIri ? packItemKey : opcPartComparisonKey);
    const readXmlPart = limits.readXmlPart ?? ((path: string) => parseOoxmlXml(readArchiveText(entries, path), path));
    const contentTypes = parseContentTypes(readXmlPart('[Content_Types].xml'), limits.allowEquivalentDefaults === true, packIri);
    if (Object.keys(contentTypes.defaults).length > budget.maxContentTypeDefaults) {
        throw new Error(`OPC content type Default count limit exceeded: ${Object.keys(contentTypes.defaults).length} > ${budget.maxContentTypeDefaults}`);
    }
    if (Object.keys(contentTypes.overrides).length > budget.maxContentTypeOverrides) {
        throw new Error(`OPC content type Override count limit exceeded: ${Object.keys(contentTypes.overrides).length} > ${budget.maxContentTypeOverrides}`);
    }
    const relationshipParts = [...entries.keys()]
        .filter(isRelationshipPart)
        .sort((left, right) => left === '_rels/.rels' ? -1 : right === '_rels/.rels' ? 1 : left.localeCompare(right));
    if (relationshipParts.length > budget.maxRelationshipParts) {
        throw new Error(`OPC relationship part count limit exceeded: ${relationshipParts.length} > ${budget.maxRelationshipParts}`);
    }
    let totalRelationships = 0;
    const relationshipSets: OoxmlPackageRelationshipSet[] = [];
    for (const relationshipPart of relationshipParts) {
        yield;
        const relationshipSet = parseRelationshipSet(entries, relationshipPart, resolvePart, readXmlPart, packIri);
        if (relationshipSet.relationships.length > budget.maxRelationshipsPerPart) {
            throw new Error(`OPC relationships per part limit exceeded in ${relationshipPart}: ${relationshipSet.relationships.length} > ${budget.maxRelationshipsPerPart}`);
        }
        totalRelationships += relationshipSet.relationships.length;
        if (totalRelationships > budget.maxTotalRelationships) {
            throw new Error(`OPC total relationship count limit exceeded: ${totalRelationships} > ${budget.maxTotalRelationships}`);
        }
        relationshipSets.push(relationshipSet);
    }
    const propertyParts = Object.freeze({
        ...optionalRelatedPart(entries, relationshipSets, properties.core, 'core'),
        ...optionalRelatedPart(entries, relationshipSets, properties.extended, 'extended'),
        ...optionalRelatedPart(entries, relationshipSets, properties.custom, 'custom'),
    });
    return Object.freeze({
        contentTypes,
        relationshipSets: Object.freeze(relationshipSets),
        propertyParts,
        properties: packIri ? Object.freeze({
            core: Object.freeze(parseSimpleProperties(entries, propertyParts.core, readXmlPart)),
            extended: Object.freeze(parseSimpleProperties(entries, propertyParts.extended, readXmlPart, true)),
            custom: Object.freeze(parseCustomProperties(entries, propertyParts.custom, readXmlPart, limits.allowUnnamedCustomProperties === true)),
        }) : readOoxmlPackageProperties(propertyParts, readXmlPart, limits.projectCustomProperties),
        specialParts: Object.freeze({
            macros: relatedParts(entries, relationshipSets, ({ type }) => type.endsWith('/vbaProject')),
            signatures: relatedParts(entries, relationshipSets, ({ type }) => type === 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature'),
            thumbnails: relatedParts(entries, relationshipSets, ({ type }) => type === 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail'),
            embeddedObjects: relatedParts(entries, relationshipSets, ({ type }) => type.endsWith('/oleObject') || type.endsWith('/package')),
            customXml: relatedParts(entries, relationshipSets, ({ type }) => type.endsWith('/customXml')),
        }),
    });
}
function optionalRelatedPart(entries: OoxmlEntrySource, relationshipSets: readonly OoxmlPackageRelationshipSet[], relationshipTypes: readonly string[], property: 'core' | 'extended' | 'custom'): Readonly<Partial<Record<'core' | 'extended' | 'custom', string>>> {
    const root = relationshipSets.find(({ sourcePart }) => sourcePart === '');
    const matches = root?.relationships.filter(({ type }) => relationshipTypes.includes(type)) ?? [];
    if (matches.length > 1)
        throw new Error(`OPC package has multiple ${property} property relationships`);
    const relationship = matches[0];
    if (!relationship)
        return Object.freeze({});
    if (relationship.targetMode !== 'Internal')
        throw new Error(`OPC ${property} property relationship must be internal`);
    if (!entries.has(relationship.resolvedTarget)) {
        throw new Error(`OPC ${property} property part is missing: ${relationship.resolvedTarget}`);
    }
    return Object.freeze({ [property]: relationship.resolvedTarget });
}
function relatedParts(entries: OoxmlEntrySource, relationshipSets: readonly OoxmlPackageRelationshipSet[], predicate: (relationship: OoxmlPackageRelationship) => boolean): readonly string[] {
    const targets = new Set<string>();
    for (const relationshipSet of relationshipSets) {
        for (const relationship of relationshipSet.relationships) {
            if (relationship.targetMode === 'Internal'
                && predicate(relationship)
                && entries.has(relationship.resolvedTarget))
                targets.add(relationship.resolvedTarget);
        }
    }
    return Object.freeze([...targets].sort());
}
function packageModelBudget(limits: OoxmlPackageModelLimits): ResolvedOoxmlPackageModelLimits {
    const value = (name: keyof ResolvedOoxmlPackageModelLimits) => {
        const candidate = limits[name] ?? DEFAULT_PACKAGE_MODEL_LIMITS[name];
        if (!Number.isSafeInteger(candidate) || (candidate) <= 0) {
            throw new TypeError(`OPC package model ${name} must be a positive safe integer`);
        }
        return candidate;
    };
    return {
        maxRelationshipParts: value('maxRelationshipParts'),
        maxRelationshipsPerPart: value('maxRelationshipsPerPart'),
        maxTotalRelationships: value('maxTotalRelationships'),
        maxContentTypeDefaults: value('maxContentTypeDefaults'),
        maxContentTypeOverrides: value('maxContentTypeOverrides'),
    };
}
export function ooxmlContentTypeForPart(contentTypes: OoxmlContentTypesModel, partPath: string): string | undefined {
    const normalized = normalizePartPath(partPath);
    if (!normalized)
        return undefined;
    const extension = (contentTypes.packIri ? normalized.toLowerCase() : normalized).endsWith('.rels')
        ? 'rels'
        : path.posix.extname(normalized).slice(1).toLowerCase();
    return contentTypes.overrides[`/${normalized}`]
        ?? contentTypes.overrideKeys?.get(contentTypes.packIri ? packItemKey(normalized) : opcPartComparisonKey(normalized))
        ?? (Object.hasOwn(contentTypes.defaults, extension) ? contentTypes.defaults[extension] : undefined);
}
// Validate the package entry point without parsing application-specific
// markup, following external links or expanding unrelated media.
export function officeEntry(bytes: Uint8Array, packIri: boolean) {
    const manifest = '[Content_Types].xml';
    const root = '_rels/.rels';
    const parts = readOoxmlArchive(bytes, { packIri }, undefined, undefined,
        name => name !== manifest && name !== root);
    const read = (name: string) => parseOoxmlXml(readArchiveText(parts, name), name);
    const contentTypes = parseContentTypes(read(manifest), true, packIri);
    const resolve = createOoxmlPartLookup(parts, packIri ? packItemKey : opcPartComparisonKey);
    const rootSet = parseRelationshipSet(parts, root, resolve, read, packIri);
    const relationships = rootSet.relationships;
    const entries = relationships.filter(({type}) => type === OOXML_NAMESPACE.relationshipAttributes + '/officeDocument'
        || type === OOXML_NAMESPACE.strictRelationshipAttributes + '/officeDocument');
    if (entries.length !== 1 || itemAt(entries, 0).targetMode !== 'Internal')
        throw new Error('Expected a single internal Office document part');
    const target = itemAt(entries, 0).resolvedTarget;
    const type = ooxmlContentTypeForPart(contentTypes, target);
    if (!type || !parts.get(target)?.byteLength) throw new Error('Missing document part or content type');
    // Check well-formedness all the way to the closing tag without making
    // a second application AST. Prefix changes do not change the root name.
    let documentName: string | undefined;
    const parser = new SaxesParser({ xmlns: true, fileName: target });
    parser.on('opentag', tag => { documentName ??= JSON.stringify([tag.uri,tag.local]); });
    parser.on('doctype', () => { throw new Error('Unexpected document type declaration'); });
    parser.write(readArchiveText(parts, target)).close();
    const size = (name: string) => name ? ooxmlResourceStatus(parts,name)?.size ?? parts.get(name)?.byteLength : 0;
    const retained = new Set<string>();
    for (const link of relationships) {
        if (link !== entries[0] && !managedMetadata.has(link.type)) retained.add(link.id);
    }
    const contentType = (name: string) => ooxmlContentTypeForPart(contentTypes, name);
    const links = (name: string) => {
        if (name === root) return rootSet;
        const member = resolve(name);
        return member && isRelationshipPart(member) ? parseRelationshipSet(parts, member, resolve, read, packIri) : undefined;
    };
    return { type, documentName, parts, resolve, size, retained, contentType, links };
}

export function resolveOoxmlOfficeDocumentPart(entries: OoxmlEntrySource, expectation: OoxmlOfficeDocumentPartExpectation, packageModel: OoxmlPackageModel = parseOoxmlPackageModel(entries)): string {
    const rootRelationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === '');
    const officeDocumentRelationships = rootRelationships?.relationships.filter(({ type }) => expectation.relationshipTypes.includes(type)) ?? [];
    if (officeDocumentRelationships.length === 0) {
        throw new Error(`Invalid ${expectation.label} package: officeDocument relationship is missing`);
    }
    if (officeDocumentRelationships.length !== 1) {
        throw new Error(`Invalid ${expectation.label} package: multiple officeDocument relationships were found`);
    }
    const relationship = itemAt(officeDocumentRelationships, 0);
    if (relationship.targetMode !== 'Internal') {
        throw new Error(`Invalid ${expectation.label} package: officeDocument relationship must be internal`);
    }
    if (!entries.has(relationship.resolvedTarget)) {
        throw new Error(`Invalid ${expectation.label} package: officeDocument target is missing: ${relationship.resolvedTarget}`);
    }
    const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, relationship.resolvedTarget);
    if (!contentType || !expectation.contentTypes.includes(contentType)) {
        const part = expectation.label === 'XLSX' ? 'workbook' : 'main part';
        throw new Error(`Invalid ${expectation.label} package: ${part} content type is invalid: ${contentType ?? '<missing>'}`);
    }
    return relationship.resolvedTarget;
}
function parseContentTypes(document: OoxmlXmlDocument, allowEquivalentDefaults: boolean, packIri: boolean): OoxmlContentTypesModel {
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.namespaceUri === OOXML_NAMESPACE.contentTypes
        && node.name.localName === 'Types');
    if (!root)
        throw new Error('OPC content types root is missing');
    const defaults: Record<string, string> = {};
    const overrides: Record<string, string> = {};
    const overrideKeys = new Map<string, string>();
    const diagnostics: NonNullable<OoxmlContentTypesModel['diagnostics']>[number][] = [];
    for (const element of childOoxmlElements(root, OOXML_NAMESPACE.contentTypes)) {
        if (element.name.localName !== 'Default' && element.name.localName !== 'Override')
            continue;
        const contentType = getOoxmlAttribute(element, undefined, 'ContentType');
        if (!contentType)
            throw new Error(`OPC ${element.name.localName} ContentType is missing`);
        if (element.name.localName === 'Default') {
            const extension = getOoxmlAttribute(element, undefined, 'Extension')?.trim().toLowerCase();
            if (!extension || extension.includes('.'))
                throw new Error('OPC Default Extension is invalid');
            if (Object.hasOwn(defaults, extension)) {
                if (allowEquivalentDefaults && defaults[extension] === contentType) {
                    diagnostics.push({ code: 'duplicate-default', extension, contentType });
                    continue;
                }
                throw new Error(`Duplicate OPC Default content type: ${extension}`);
            }
            Object.defineProperty(defaults, extension, { value: contentType, enumerable: true });
        }
        else if (element.name.localName === 'Override') {
            const raw = getOoxmlAttribute(element, undefined, 'PartName') ?? '';
            const normalized = normalizePartPath(raw);
            if (!raw.startsWith('/') || !normalized)
                throw new Error(`OPC Override PartName is invalid: ${raw}`);
            const partName = `/${normalized}`;
            const key = packIri ? packPartKey(raw.slice(1)) : opcPartComparisonKey(normalized);
            if (overrideKeys.has(key))
                throw new Error(`Duplicate OPC Override content type: ${partName}`);
            overrides[partName] = contentType;
            overrideKeys.set(key, contentType);
        }
    }
    return Object.freeze({ defaults: Object.freeze(defaults), overrides: Object.freeze(overrides), overrideKeys, ...(packIri ? {packIri} : {}),
        ...(diagnostics.length ? { diagnostics: Object.freeze(diagnostics) } : {}) });
}
function isRelationshipPart(partPath: string) { return partPath.toLowerCase().endsWith('.rels'); }
function parseRelationshipSet(entries: OoxmlEntrySource, relationshipPart: string, resolvePart: ReturnType<typeof createOoxmlPartLookup>, readXmlPart: ((path: string) => OoxmlXmlDocument) | undefined | undefined, packIri = false): OoxmlPackageRelationshipSet {
    const logicalSource = sourcePartForRelationships(relationshipPart);
    const sourcePart = logicalSource && (resolvePart(logicalSource) ?? logicalSource);
    const document = readXmlPart ? readXmlPart(relationshipPart) : parseOoxmlXml(readArchiveText(entries, relationshipPart), relationshipPart);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element'
        && node.name.namespaceUri === OOXML_NAMESPACE.relationships
        && node.name.localName === 'Relationships');
    if (!root)
        throw new Error(`OPC relationships root is missing: ${relationshipPart}`);
    const ids = new Set<string>();
    const relationships = childOoxmlElements(root, OOXML_NAMESPACE.relationships, 'Relationship')
        .map((element) => {
            const id = getOoxmlAttribute(element, undefined, 'Id')?.trim() ?? '';
            const type = getOoxmlAttribute(element, undefined, 'Type')?.trim() ?? '';
            const target = getOoxmlAttribute(element, undefined, 'Target') ?? '';
            if (!id || !type || !target)
                throw new Error(`OPC relationship is incomplete: ${relationshipPart}`);
            if (ids.has(id))
                throw new Error(`Duplicate relationship Id ${id} in ${relationshipPart}`);
            ids.add(id);
            const targetMode = getOoxmlAttribute(element, undefined, 'TargetMode') ?? 'Internal';
            if (targetMode !== 'External' && targetMode !== 'Internal') throw new Error(`Invalid OPC TargetMode in ${relationshipPart}: ${targetMode}`);
            const fragmentIndex = target.indexOf('#');
            let resolvedTarget = target;
            if (targetMode === 'Internal') {
                if (packIri) {
                    resolvedTarget = packIri ? resolvePackTarget(sourcePart, target) : resolveOoxmlInternalRelationshipTarget(sourcePart, target);
                    const [name = resolvedTarget] = resolvedTarget.split(/[?#]/u, 1);
                    resolvedTarget = (resolvePart(name) ?? name) + resolvedTarget.slice(name.length);
                } else {
                    const resolved = resolveOoxmlInternalRelationshipTarget(sourcePart, target, type);
                    const [name] = resolved.split(/[?#]/u, 1);
                    // The query remains in target for serialization. It does not identify a different part.
                    resolvedTarget = (resolvePart(name) ?? name) + (fragmentIndex >= 0 ? target.slice(fragmentIndex) : '');
                }
            }
            return Object.freeze({
                id, type, target, targetMode, resolvedTarget,
                ...(fragmentIndex >= 0 ? { fragment: target.slice(fragmentIndex + 1) } : {}),
                ...(targetMode === 'External' && !validExternalRelationshipTarget(target, packIri) ? { diagnostic: 'invalid-external-uri' } : {}),
            });
        });
    return Object.freeze({
        sourcePart,
        relationshipPart,
        relationships: Object.freeze(relationships),
    });
}
function sourcePartForRelationships(relationshipPart: string): string {
    if (relationshipPart.toLowerCase() === '_rels/.rels')
        return '';
    const match = /^(.*\/)?_rels\/([^/]+)\.rels$/iu.exec(relationshipPart);
    if (!match || match[2] === '.' || itemAt(match, 2).endsWith('.rels'))
        throw new Error(`Invalid OPC relationship part name: ${relationshipPart}`);
    return `${match[1] ?? ''}${match[2]}`;
}
function validExternalRelationshipTarget(target: string, packIri: boolean) {
    if (/^pack:/iu.test(target)) {
        try { (packIri ? parsePresentationPackIri : parsePackIri)(target); return true; } catch { return false; }
    }
    if (packIri && /[^\x00-\x7f]/u.test(target)) return false;
    if (!target || /[^\u00A0-\uD7FF\uF900-\uFDCF\uFDF0-\uFFEF\u{10000}-\u{EFFFD}A-Za-z0-9:/?#\[\]@!$&'()*+,;=._~%-]|%(?![\dA-Fa-f]{2})/u.test(target)
        || target.indexOf('#') !== target.lastIndexOf('#')) return false;
    const first = itemAt(target.split(/[/?#]/u, 1), 0);
    if (first.includes(':') && !/^[A-Za-z][A-Za-z0-9+.-]*:/u.test(first)) return false;
    const authority = /^(?:[A-Za-z][A-Za-z0-9+.-]*:)?\/\/([^/?#]*)/u.exec(target)?.[1];
    if (authority !== undefined) {
        try {
            // The URL parser checks host and bracket syntax. Keep the OPC URI exactly as supplied.
            new URL(target, 'https://opc.invalid/');
        } catch { return false; }
    }
    return true;
}
function parseSimpleProperties(entries: OoxmlEntrySource, partPath: string | undefined, readXmlPart: (path: string) => OoxmlXmlDocument, coerce?: boolean): Record<string, OoxmlPropertyValue> {
    if (!partPath || !entries.has(partPath))
        return {};
    const document = readXmlPart(partPath);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element');
    if (!root)
        return {};
    const namespaces = coerce ? extendedPropertyNamespaces : corePropertyNamespaces;
    if (coerce ? !namespaces.has(root.name.namespaceUri) : root.name.namespaceUri !== corePropertiesNamespace) return {};
    return Object.fromEntries(childOoxmlElements(root).filter(({ name }) => namespaces.has(name.namespaceUri)).map((element) => [
        element.name.localName,
        coerce ? coercePropertyValue(elementText(element)) : elementText(element),
    ]));
}
const corePropertiesNamespace = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const corePropertyNamespaces = new Set([corePropertiesNamespace, 'http://purl.org/dc/elements/1.1/', 'http://purl.org/dc/terms/']);
const extendedPropertyNamespaces = new Set(['http://schemas.openxmlformats.org/officeDocument/2006/extended-properties', 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties']);
function parseCustomProperties(entries: OoxmlEntrySource, partPath: string | undefined, readXmlPart: (path: string) => OoxmlXmlDocument, allowUnnamed: boolean): OoxmlCustomProperty[] {
    if (!partPath || !entries.has(partPath))
        return [];
    const document = readXmlPart(partPath);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element');
    if (!root)
        return [];
    return childOoxmlElements(root)
        .filter(({ name }) => name.localName === 'property')
        .map((property) => {
        const name = getOoxmlAttribute(property, undefined, 'name') ?? '';
        const formatId = getOoxmlAttribute(property, undefined, 'fmtid') ?? '';
        const propertyId = Number(getOoxmlAttribute(property, undefined, 'pid'));
        const valueElement = childOoxmlElements(property)[0];
        if ((!name && !allowUnnamed) || !formatId || !Number.isSafeInteger(propertyId) || !valueElement) {
            throw new Error(`Invalid OPC custom property: ${name || '<unnamed>'}`);
        }
        return Object.freeze({
            name,
            propertyId,
            formatId,
            valueType: valueElement.name.localName,
            value: coerceCustomPropertyValue(valueElement.name.localName, elementText(valueElement)),
        });
    });
}
function coerceCustomPropertyValue(type: string, value: string): OoxmlPropertyValue {
    if (type === 'bool')
        return value.trim().toLowerCase() === 'true' || value.trim() === '1';
    if (/^(?:i1|i2|i4|i8|int|ui1|ui2|ui4|ui8|uint|r4|r8|decimal)$/u.test(type)) {
        const number = Number(value);
        if (!Number.isFinite(number))
            throw new Error(`Invalid OPC custom numeric property: ${value}`);
        return number;
    }
    return value;
}
function coercePropertyValue(value: string): OoxmlPropertyValue {
    const trimmed = value.trim();
    if (trimmed === 'true')
        return true;
    if (trimmed === 'false')
        return false;
    if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/u.test(trimmed)) {
        const number = Number(trimmed);
        if (Number.isFinite(number))
            return number;
    }
    return value;
}
function elementText(element: OoxmlXmlElement): string {
    return element.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        if (node.kind === 'element')
            return elementText(node);
        return '';
    }).join('');
}
