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
// OPC §6.3–6.5. Preserve the spelling in the XML. Only the part name is a ZIP lookup key.
import { opcPartComparisonKey } from '../opc/package.js';

const badIri = /[\u0000-\u0020\u007f-\u009f<>"{}|\\^`]|%(?![a-f\d]{2})/iu;
const scheme = /^[a-z][a-z\d+.\-]*:/iu;
const officeType = /^http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships\/(.+)$/u;
const wholePart = new Set(['officeDocument', 'worksheet', 'chartsheet', 'dialogsheet', 'drawing', 'chart', 'styles',
    'theme', 'sharedStrings', 'table', 'comments', 'extended-properties', 'custom-properties', 'extendedProperties', 'customProperties']);
export const isOfficeHyperlink = (type: string) => officeType.exec(type)?.[1] === 'hyperlink';
const invalid = (value: string) => new TypeError(`Invalid OPC pack IRI: ${value}`);

function packageKey(iri: string) {
    if (!scheme.test(iri) || /^pack:/iu.test(iri) || badIri.test(iri) || iri.includes('#')) throw invalid(iri);
    // The host and default port normalize by scheme. Do not fold the package path or query.
    return new URL(iri).href.replace(/%[a-f\d]{2}/giu, escape => {
        const char = String.fromCharCode(parseInt(escape.slice(1), 16));
        return /[a-z\d._~-]/iu.test(char) ? char : escape.toUpperCase();
    });
}

export function assertOpcPartName(name: string) {
    if (!name.startsWith('/') || name.includes('//') || badIri.test(name) || /[?#\[\]]/u.test(name)
        || /\.(?:\/|$)/u.test(name) || name.endsWith('/')) throw invalid(name);
    // §6.2.2.2 requires unreserved characters to appear literally in a part name.
    for (const match of name.matchAll(/(?:%[a-f\d]{2})+/giu)) {
        if (/[a-zA-Z0-9._~\-\u00A0-\uD7FF\uF900-\uFDCF\uFDF0-\uFFEF\u{10000}-\u{EFFFD}]/u.test(decodeURIComponent(match[0]))) throw invalid(name);
    }
    opcPartComparisonKey(name.slice(1)); // Includes encoded separators, controls and dot segments.
}

export function composePackIri(packageIri: string, part = '/') {
    const resource = itemAt(packageIri.split('#', 1), 0);
    packageKey(resource);
    // §6.3.2 spells ':' as %3c. Also accept the RFC encoding %3A on input.
    const authority = resource.replace(/[%?@:,\[\]]/gu, char =>
        char === ':' ? '%3c' : '%' + char.charCodeAt(0).toString(16)).replaceAll('/', ',');
    if (part !== '/') assertOpcPartName(part);
    return 'pack://' + authority + part;
}

export function parsePackIri(value: string) {
    const match = /^pack:\/\/([^/?#]+)(\/[^?#]*)?(?:\?([^#]*))?(?:#([^#]*))?$/iu.exec(value);
    if (!match || badIri.test(value) || /[:@\[\]]/u.test(itemAt(match, 1))) throw invalid(value);
    const resource = itemAt(match, 1).replaceAll(',', '/').replace(/%[0-7][a-f\d]/giu, escape =>
        escape.toLowerCase() === '%3c' ? ':' : String.fromCharCode(parseInt(escape.slice(1), 16)));
    packageKey(resource);
    const part = match[2] || '/';
    if (part !== '/') assertOpcPartName(part);
    return { packageIri: resource, part, query: match[3], fragment: match[4] };
}

export function equivalentPackIris(first: string, second: string) {
    const a = parsePackIri(first), b = parsePackIri(second);
    const key = (part: string) => part === '/' ? '' : opcPartComparisonKey(part.slice(1));
    return packageKey(a.packageIri) === packageKey(b.packageIri) && key(a.part) === key(b.part);
}

export function resolveOoxmlInternalRelationshipTarget(sourcePart: string, target: string, type?: string) {
    const end = target.search(/[?#]/u);
    const path = end < 0 ? target : target.slice(0, end);
    if (scheme.test(path)) throw new Error(`Internal OPC relationship target cannot be an absolute URI: ${target}`);
    if (path.includes('//') || target.includes('\\') || target.indexOf('#') !== target.lastIndexOf('#')
        || /[\u0000-\u001F\u007F]|%(?![A-F\d]{2})/iu.test(target) || itemAt(path.split('/', 1), 0).includes(':')) {
        throw new Error(`Unsafe OPC relationship target: ${target}`);
    }
    if (target.includes('#') && type) {
        // §9.1.2 and §15.3. External relationships allow fragments. Internal hyperlinks
        // navigate from a part. Structural links identify whole parts. Leave private types opaque.
        const office = officeType.exec(type)?.[1];
        if (type.startsWith('http://schemas.openxmlformats.org/package/2006/relationships/')
            || office === 'hyperlink' && !sourcePart || office && wholePart.has(office)) {
            throw new Error(`Invalid fragment on internal OPC relationship: ${type}`);
        }
    }
    const source = sourcePart.replace(/^\//u, '');
    const parts = path.startsWith('/') || !source ? [] : source.split('/');
    if (path) {
        if (!path.startsWith('/')) parts.pop();
        if (/(?:^|\/)\.{0,2}$/u.test(path)) throw new Error(`Unsafe OPC relationship target: ${target}`);
        for (const segment of path.split('/')) {
            if (segment === '..') {
                if (!parts.pop()) throw new Error(`Unsafe OPC relationship target: ${target}`);
            } else if (segment && segment !== '.') parts.push(segment);
        }
    }
    const name = parts.join('/');
    if (!name || !target || /\.(?:\/|$)/u.test(name)) throw new Error(`Unsafe OPC relationship target: ${target}`);
    try { opcPartComparisonKey(name); }
    catch (cause) { throw new Error(`Unsafe OPC relationship target: ${target}`, { cause }); }
    return name + (end < 0 ? '' : target.slice(end));
}

export function resolvePackReference(packageIri: string, sourcePart: string, target: string, mode: 'Internal' | 'External') {
    if (mode === 'External') {
        packageKey(packageIri);
        return new URL(target, packageIri).href;
    }
    const resolved = resolveOoxmlInternalRelationshipTarget(sourcePart, target);
    const name = itemAt(resolved.split(/[?#]/u, 1), 0);
    return composePackIri(packageIri, '/' + name) + resolved.slice(name.length);
}
