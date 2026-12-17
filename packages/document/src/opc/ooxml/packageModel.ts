// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/ooxml/packageModel.mjs
import * as path from 'node:path';
import { parsePackIri, resolveOoxmlInternalRelationshipTarget } from './packIri.js';
export { composePackIri, parsePackIri, equivalentPackIris, resolvePackReference, resolveOoxmlInternalRelationshipTarget } from './packIri.js';
import { createOoxmlPartLookup, opcPartComparisonKey, readArchiveText } from '../opc/package.js';
import { normalizePartPath } from '../projection/pathUtils.js';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from './xmlAst.js';
import { OOXML_NAMESPACE } from './namespaces.js';
import { readOoxmlPackageProperties } from './propertyValues.js';
export function discoverOoxmlDigitalSignatureParts(entries) {
    const resolvePart = createOoxmlPartLookup(entries);
    const relationshipSets = [...entries.keys()]
        .filter(isRelationshipPart)
        .sort((left, right) => left === '_rels/.rels' ? -1 : right === '_rels/.rels' ? 1 : left.localeCompare(right))
        .map((relationshipPart) => parseRelationshipSet(entries, relationshipPart, resolvePart));
    return relatedParts(entries, relationshipSets, ({ type }) => type === 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature');
}
const DEFAULT_PACKAGE_MODEL_LIMITS = Object.freeze({
    maxRelationshipParts: 20_000,
    maxRelationshipsPerPart: 1_000_000,
    maxTotalRelationships: 4_000_000,
    maxContentTypeDefaults: 100_000,
    maxContentTypeOverrides: 1_000_000,
});
export function parseOoxmlPackageModel(entries, limits = {}) {
    const budget = packageModelBudget(limits);
    const resolvePart = createOoxmlPartLookup(entries);
    const readXmlPart = limits.readXmlPart ?? (path => parseOoxmlXml(readArchiveText(entries, path), path));
    const contentTypes = parseContentTypes(readXmlPart('[Content_Types].xml'), limits.allowEquivalentDefaults === true);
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
    const relationshipSets = relationshipParts.map((relationshipPart) => {
        const relationshipSet = parseRelationshipSet(entries, relationshipPart, resolvePart, readXmlPart);
        if (relationshipSet.relationships.length > budget.maxRelationshipsPerPart) {
            throw new Error(`OPC relationships per part limit exceeded in ${relationshipPart}: ${relationshipSet.relationships.length} > ${budget.maxRelationshipsPerPart}`);
        }
        totalRelationships += relationshipSet.relationships.length;
        if (totalRelationships > budget.maxTotalRelationships) {
            throw new Error(`OPC total relationship count limit exceeded: ${totalRelationships} > ${budget.maxTotalRelationships}`);
        }
        return relationshipSet;
    });
    const propertyParts = Object.freeze({
        ...optionalRelatedPart(entries, relationshipSets, [
            'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
        ], 'core'),
        ...optionalRelatedPart(entries, relationshipSets, [
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
            'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties',
            'http://purl.oclc.org/ooxml/officeDocument/relationships/extended-properties',
        ], 'extended'),
        ...optionalRelatedPart(entries, relationshipSets, [
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
            'http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties',
            'http://purl.oclc.org/ooxml/officeDocument/relationships/custom-properties',
        ], 'custom'),
    });
    return Object.freeze({
        contentTypes,
        relationshipSets: Object.freeze(relationshipSets),
        propertyParts,
        properties: readOoxmlPackageProperties(propertyParts, readXmlPart, limits.projectCustomProperties),
        specialParts: Object.freeze({
            macros: relatedParts(entries, relationshipSets, ({ type }) => type.endsWith('/vbaProject')),
            signatures: relatedParts(entries, relationshipSets, ({ type }) => type === 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature'),
            thumbnails: relatedParts(entries, relationshipSets, ({ type }) => type === 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail'),
            embeddedObjects: relatedParts(entries, relationshipSets, ({ type }) => type.endsWith('/oleObject') || type.endsWith('/package')),
            customXml: relatedParts(entries, relationshipSets, ({ type }) => type.endsWith('/customXml')),
        }),
    });
}
function optionalRelatedPart(entries, relationshipSets, relationshipTypes, property) {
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
function relatedParts(entries, relationshipSets, predicate) {
    const targets = new Set();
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
function packageModelBudget(limits) {
    const value = (name) => {
        const candidate = limits[name] ?? DEFAULT_PACKAGE_MODEL_LIMITS[name];
        if (!Number.isSafeInteger(candidate) || candidate <= 0) {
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
export function ooxmlContentTypeForPart(contentTypes, partPath) {
    const normalized = normalizePartPath(partPath);
    if (!normalized)
        return undefined;
    const extension = normalized.endsWith('.rels')
        ? 'rels'
        : path.posix.extname(normalized).slice(1).toLowerCase();
    return contentTypes.overrides[`/${normalized}`]
        ?? contentTypes.overrideKeys.get(opcPartComparisonKey(normalized))
        ?? (Object.hasOwn(contentTypes.defaults, extension) ? contentTypes.defaults[extension] : undefined);
}
export function resolveOoxmlOfficeDocumentPart(entries, expectation, packageModel = parseOoxmlPackageModel(entries)) {
    const rootRelationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === '');
    const officeDocumentRelationships = rootRelationships?.relationships.filter(({ type }) => expectation.relationshipTypes.includes(type)) ?? [];
    if (officeDocumentRelationships.length === 0) {
        throw new Error(`Invalid ${expectation.label} package: officeDocument relationship is missing`);
    }
    if (officeDocumentRelationships.length !== 1) {
        throw new Error(`Invalid ${expectation.label} package: multiple officeDocument relationships were found`);
    }
    const relationship = officeDocumentRelationships[0];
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
function parseContentTypes(document, allowEquivalentDefaults) {
    const root = document.children.find((node) => node.kind === 'element'
        && node.name.namespaceUri === OOXML_NAMESPACE.contentTypes
        && node.name.localName === 'Types');
    if (!root)
        throw new Error('OPC content types root is missing');
    const defaults = {};
    const overrides = {};
    const overrideKeys = new Map();
    const diagnostics = [];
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
            const key = opcPartComparisonKey(normalized);
            if (overrideKeys.has(key))
                throw new Error(`Duplicate OPC Override content type: ${partName}`);
            overrides[partName] = contentType;
            overrideKeys.set(key, contentType);
        }
    }
    return Object.freeze({ defaults: Object.freeze(defaults), overrides: Object.freeze(overrides), overrideKeys,
        ...(diagnostics.length ? { diagnostics: Object.freeze(diagnostics) } : {}) });
}
function isRelationshipPart(partPath) { return partPath.toLowerCase().endsWith('.rels'); }
function parseRelationshipSet(entries, relationshipPart, resolvePart, readXmlPart) {
    const logicalSource = sourcePartForRelationships(relationshipPart);
    const sourcePart = logicalSource && (resolvePart(logicalSource) ?? logicalSource);
    const document = readXmlPart ? readXmlPart(relationshipPart) : parseOoxmlXml(readArchiveText(entries, relationshipPart), relationshipPart);
    const root = document.children.find((node) => node.kind === 'element'
        && node.name.namespaceUri === OOXML_NAMESPACE.relationships
        && node.name.localName === 'Relationships');
    if (!root)
        throw new Error(`OPC relationships root is missing: ${relationshipPart}`);
    const ids = new Set();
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
                const resolved = resolveOoxmlInternalRelationshipTarget(sourcePart, target, type);
                const [name] = resolved.split(/[?#]/u, 1);
                // The query remains in target for serialization. It does not identify a different part.
                resolvedTarget = (resolvePart(name) ?? name) + (fragmentIndex >= 0 ? target.slice(fragmentIndex) : '');
            }
            return Object.freeze({
                id, type, target, targetMode, resolvedTarget,
                ...(fragmentIndex >= 0 ? { fragment: target.slice(fragmentIndex + 1) } : {}),
                ...(targetMode === 'External' && !validExternalRelationshipTarget(target) ? { diagnostic: 'invalid-external-uri' } : {}),
            });
        });
    return Object.freeze({
        sourcePart,
        relationshipPart,
        relationships: Object.freeze(relationships),
    });
}
function sourcePartForRelationships(relationshipPart) {
    if (relationshipPart.toLowerCase() === '_rels/.rels')
        return '';
    const match = /^(.*\/)?_rels\/([^/]+)\.rels$/iu.exec(relationshipPart);
    if (!match || match[2] === '.' || match[2].endsWith('.rels'))
        throw new Error(`Invalid OPC relationship part name: ${relationshipPart}`);
    return `${match[1] ?? ''}${match[2]}`;
}
function validExternalRelationshipTarget(target) {
    if (/^pack:/iu.test(target)) {
        try { parsePackIri(target); return true; } catch { return false; }
    }
    if (!target || /[^\u00A0-\uD7FF\uF900-\uFDCF\uFDF0-\uFFEF\u{10000}-\u{EFFFD}A-Za-z0-9:/?#\[\]@!$&'()*+,;=._~%-]|%(?![\dA-Fa-f]{2})/u.test(target)
        || target.indexOf('#') !== target.lastIndexOf('#')) return false;
    const first = target.split(/[/?#]/u, 1)[0];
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
