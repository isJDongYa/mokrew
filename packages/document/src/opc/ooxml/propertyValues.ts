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
import { childOoxmlElements, getOoxmlAttribute } from './xmlAst.js';
import { OOXML_NAMESPACE } from './namespaces.js';

import type { OoxmlXmlElement as Element, OoxmlPropertyVariant, OoxmlCustomProperty } from './types.js';
type Diagnostic = { partPath: string; field: string; message: string };
const dc = 'http://purl.org/dc/elements/1.1/';
const terms = 'http://purl.org/dc/terms/';
const xsi = 'http://www.w3.org/2001/XMLSchema-instance';
const xml = OOXML_NAMESPACE.xml;
const strict = 'http://purl.oclc.org/ooxml/officeDocument/';
const valueNamespaces = new Set([strict + 'docPropsVTypes', 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes']);
const countFields = new Set(['Pages', 'Words', 'Characters', 'Lines', 'Paragraphs', 'Slides', 'Notes', 'TotalTime',
    'HiddenSlides', 'MMClips', 'CharactersWithSpaces', 'DocSecurity']);
const flags = new Set(['ScaleCrop', 'LinksUpToDate', 'SharedDoc', 'HyperlinksChanged']);
const vectorTypes = new Set('variant i1 i2 i4 i8 ui1 ui2 ui4 ui8 r4 r8 lpstr lpwstr bstr date filetime bool cy error clsid'.split(' '));
const arrayTypes = new Set('variant i1 i2 i4 int ui1 ui2 ui4 uint r4 r8 decimal bstr date bool cy error'.split(' '));
const namespaces = new Map([
    ...['creator', 'description', 'identifier', 'language', 'subject', 'title'].map(name => [name, dc] as const),
    ...['created', 'modified'].map(name => [name, terms] as const),
    ...['category', 'contentStatus', 'keywords', 'lastModifiedBy', 'lastPrinted', 'revision', 'version'].map(name => [name, OOXML_NAMESPACE.coreProperties] as const),
]);

function text(element: Element) {
    return element.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('');
}
class MetadataValueError extends TypeError { }
function fail(message: string): never { throw new MetadataValueError('Invalid OOXML property ' + message); }

// Validate the actual calendar date. Date.parse accepts, for instance, February 31.
export function validPropertyDate(value: string, kind: 'core' | 'filetime' | 'lastPrinted') {
    const match = /^(\d{4})(?:-(\d{2})(?:-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(Z|[+-](?:0\d|1[0-3]):[0-5]\d|[+-]14:00)?)?)?)?$/u.exec(value);
    if (!match) return false;
    const [, year, month, day, hour, minute, second, zone] = match;
    if (kind !== 'core' && !day) return false;
    if (kind === 'filetime' && !second) return false;
    if (hour && (kind === 'core' ? !zone : !second)) return false;
    const y = Number(year), m = Number(month ?? 1), d = Number(day ?? 1);
    const leap = y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0);
    return m >= 1 && m <= 12 && d >= 1 && d <= itemAt([31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31], m - 1)
        && Number(hour ?? 0) < 24 && Number(minute ?? 0) < 60 && Number(second ?? 0) < 60;
}

function integer(type: string, raw: string) {
    const value = raw.trim();
    if (!/^[+-]?\d+$/u.test(value)) fail('integer ' + type);
    const significant = value.replace(/^[+-]?0*/u, '');
    if (significant.length > 20) fail('integer overflow ' + type);
    const parsed = BigInt((value.startsWith('-') ? '-' : '') + (significant || '0'));
    const bytes = type.endsWith('int') ? 4 : Number(type.at(-1));
    const narrowed = type.startsWith('u') ? BigInt.asUintN(bytes * 8, parsed) : BigInt.asIntN(bytes * 8, parsed);
    if (narrowed !== parsed) fail('integer overflow ' + type);
    const number = Number(parsed);
    return Number.isSafeInteger(number) ? number : String(parsed);
}

function boolean(raw: string) {
    switch (raw.trim()) {
        case '0': case 'false': return false;
        case '1': case 'true': return true;
        default: return fail('boolean');
    }
}

export function checkPropertyScalar(kind: 'core' | 'extended', name: string, raw: string) {
    if (kind === 'core') {
        if (raw && (name === 'created' || name === 'modified' || name === 'lastPrinted')
            && !validPropertyDate(raw.trim(), name === 'lastPrinted' ? 'lastPrinted' : 'core')) fail('date ' + name);
    } else {
        if (countFields.has(name)) return integer('i4', raw);
        if (flags.has(name)) return boolean(raw);
        if (['HeadingPairs', 'TitlesOfParts', 'HLinks', 'DigSig'].includes(name)) fail('structured field ' + name);
    }
    return raw;
}

function readValue(element: Element, namespace: string, depth = 0): OoxmlPropertyVariant {
    const type = element.name.localName;
    if (element.name.namespaceUri !== namespace || depth > 64) fail('variant namespace or depth');
    const nodes = childOoxmlElements(element, undefined, undefined);
    const raw = text(element);
    let value: OoxmlPropertyVariant['value'] = raw;
    if (type === 'variant') {
        if (nodes.length !== 1 || raw.trim()) fail('variant cardinality');
        return readValue(itemAt(nodes, 0), namespace, depth + 1);
    }
    if (type === 'vector' || type === 'array') {
        const baseType = getOoxmlAttribute(element, '', 'baseType');
        if (baseType === undefined || !(type === 'vector' ? vectorTypes : arrayTypes).has(baseType) || raw.trim()
            || nodes.some(node => node.name.localName !== baseType)) fail(type + ' baseType');
        const limits = type === 'array' ? {
            lBounds: Number(integer('i4', getOoxmlAttribute(element, '', 'lBounds') ?? '')),
            uBounds: Number(integer('i4', getOoxmlAttribute(element, '', 'uBounds') ?? '')),
        } : undefined;
        const size = limits ? limits.uBounds - limits.lBounds + 1
            : Number(integer('ui4', getOoxmlAttribute(element, '', 'size') ?? ''));
        if (nodes.length !== size) fail(type + ' size');
        const items = Object.freeze(nodes.map(node => readValue(node, namespace, depth + 1)));
        value = Object.freeze({ baseType, size, ...limits, items });
    } else {
        if (nodes.length) fail(type + ' children');
        if (type === 'empty' || type === 'null') {
            if (raw.trim()) fail(type + ' content');
            value = null;
        } else if (type === 'bool') value = boolean(raw);
        else if (/^u?i(?:[1248]|nt)$/u.test(type)) value = integer(type, raw);
        else if (type === 'r4' || type === 'r8' || type === 'decimal') {
            if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/u.test(raw.trim())
                || !Number.isFinite(Number(raw))) fail('numeric value');
            value = type === 'decimal' ? raw.trim() : Number(raw);
        } else if ((type === 'date' || type === 'filetime') && !validPropertyDate(raw.trim(), 'filetime')) fail(type);
    }
    return Object.freeze({ valueType: type, value });
}

function coreValue(root: Element, element: Element) {
    const field = element.name.localName;
    if (namespaces.get(field) !== element.name.namespaceUri) fail('element namespace');
    const type = getOoxmlAttribute(element, xsi, 'type');
    if (field === 'created' || field === 'modified') {
        const uri = getOoxmlAttribute(element, OOXML_NAMESPACE.xmlns, 'dcterms') ?? getOoxmlAttribute(root, OOXML_NAMESPACE.xmlns, 'dcterms');
        if (type !== 'dcterms:W3CDTF' || uri !== terms) fail('xsi:type for ' + field);
    } else if (type !== undefined) fail('xsi:type for ' + field);
    const lang = getOoxmlAttribute(element, xml, 'lang');
    const children = childOoxmlElements(element, undefined, undefined);
    if (field === 'keywords' && (children.length || lang !== undefined)) {
        const items = element.children.flatMap(node => {
            if (node.kind === 'text' || node.kind === 'cdata') return [{ value: node.value, language: lang }];
            if (node.kind !== 'element') return [];
            const child = node;
            if (child.name.localName !== 'value' || child.name.namespaceUri !== OOXML_NAMESPACE.coreProperties
                || childOoxmlElements(child, undefined, undefined).length) fail('keyword');
            return [{ value: text(child), language: getOoxmlAttribute(child, xml, 'lang') ?? lang }];
        });
        return Object.freeze(items.map(item => Object.freeze(item)));
    }
    if (lang !== undefined || children.length) fail('language or children of ' + field);
    return checkPropertyScalar('core', field, text(element));
}

function extendedValue(element: Element) {
    const field = element.name.localName;
    const children = childOoxmlElements(element, undefined, undefined);
    if (field === 'HeadingPairs' || field === 'TitlesOfParts' || field === 'HLinks') {
        const vector = itemAt(children, 0);
        const baseType = field === 'TitlesOfParts' ? 'lpstr' : 'variant';
        if (children.length !== 1 || vector.name.localName !== 'vector' || !valueNamespaces.has(vector.name.namespaceUri)
            || getOoxmlAttribute(vector, '', 'baseType') !== baseType) fail('vector for ' + field);
        return readValue(vector, vector.name.namespaceUri).value;
    }
    if (field === 'DigSig' && children.length === 1 && children[0]?.name.localName === 'blob') return text(children[0]);
    if (children.length) fail('children of ' + field);
    return checkPropertyScalar('extended', field, text(element));
}

// Malformed metadata must not prevent recovery of the workbook. Exclude invalid
// values from the typed view, report the precise field and keep the source XML.
export function readOoxmlPackageProperties(parts: Record<string, string>, readPart: (path: string) => import('./types.js').OoxmlXmlDocument, projectCustom?: import('./types.js').OoxmlPackageModelLimits['projectCustomProperties']) {
    const diagnostics: Diagnostic[] = [];
    const core = new Map<string, unknown>(), extended = new Map<string, unknown>();
    const custom: OoxmlCustomProperty[] = [];
    const names = new Set<string>(), ids = new Set<string>();
    for (const kind of ['core', 'extended', 'custom']) {
        const partPath = parts[kind];
        if (!partPath) continue;
        const document = readPart(partPath);
        if (kind === 'custom' && projectCustom) {
            for (const property of projectCustom(document)) custom.push(property);
            continue;
        }
        const root = document.children.find(node => node.kind === 'element');
        const ns = root?.name.namespaceUri;
        const allowed = kind === 'core' ? [OOXML_NAMESPACE.coreProperties] : kind === 'extended'
            ? [OOXML_NAMESPACE.extendedProperties, strict + 'extendedProperties'] : [OOXML_NAMESPACE.customProperties, strict + 'customProperties'];
        if (!root || !ns || !allowed.includes(ns) || root.name.localName !== (kind === 'core' ? 'coreProperties' : 'Properties')) {
            diagnostics.push({ partPath, field: kind, message: 'Invalid property root' });
            continue;
        }
        for (const element of childOoxmlElements(root, undefined, undefined)) {
            const field = element.name.localName;
            try {
                if (kind === 'core' || kind === 'extended') {
                    if (kind === 'core' && !namespaces.has(field)) fail('unknown core field ' + field);
                    if (kind === 'extended' && element.name.namespaceUri !== ns) continue;
                    const target = kind === 'core' ? core : extended;
                    if (target.has(field)) fail('duplicate ' + field);
                    target.set(field, kind === 'core' ? coreValue(root, element) : extendedValue(element));
                    continue;
                }
                if (field !== 'property' || element.name.namespaceUri !== ns) continue;
                const name = getOoxmlAttribute(element, '', 'name') ?? '';
                const formatId = getOoxmlAttribute(element, '', 'fmtid') ?? '';
                if (!/^\{[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}\}$/iu.test(formatId)) fail('fmtid');
                const propertyId = Number(integer('i4', getOoxmlAttribute(element, '', 'pid') ?? ''));
                const id = formatId.toUpperCase() + '#' + propertyId;
                if (ids.has(id)) fail('duplicate pid ' + id);
                if (name && names.has(name)) fail('duplicate name ' + name);
                ids.add(id);
                if (name) names.add(name);
                const values = childOoxmlElements(element, undefined, undefined);
                if (values.length !== 1 || !valueNamespaces.has(itemAt(values, 0).name.namespaceUri)) fail('value of ' + name);
                const linkTarget = getOoxmlAttribute(element, '', 'linkTarget');
                custom.push(Object.freeze({
                    name, propertyId, formatId, ...(linkTarget !== undefined ? { linkTarget } : {}),
                    ...readValue(itemAt(values, 0), itemAt(values, 0).name.namespaceUri)
                }));
            } catch (error) {
                if (!(error instanceof MetadataValueError)) throw error;
                diagnostics.push({ partPath, field: kind === 'custom' ? getOoxmlAttribute(element, '', 'name') ?? field : field, message: error.message });
            }
        }
    }
    return Object.freeze({
        core: Object.freeze(Object.fromEntries(core)), extended: Object.freeze(Object.fromEntries(extended)),
        custom: Object.freeze(custom), ...(diagnostics.length ? { diagnostics: Object.freeze(diagnostics.map(item => Object.freeze(item))) } : {})
    });
}
