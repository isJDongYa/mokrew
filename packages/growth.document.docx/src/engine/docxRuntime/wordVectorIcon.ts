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
import { maxSvgBytes as maximum, svgNamespace as namespace, staticSvgSource, staticSvgElement, staticSvgAttribute } from '@mokrew/docx-shared/static-svg';
import { childOoxmlElements, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';

export const wordSvgMime = 'image/svg+xml';
export const wordSvgExtension = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
import { readDocxResourceInput } from './diagnostics.js';
const verified = new WeakMap<Uint8Array,boolean>();

export function isWordSvgResource(bytes: Uint8Array | undefined): boolean {
    if (!bytes || bytes.length > maximum) return false;
    const cached = verified.get(bytes);
    if (cached !== undefined) return cached;
    let valid=false;
    try { valid=isWordSvgImage(new TextDecoder('utf-8',{fatal:true}).decode(bytes)) }
    catch { /* Malformed vector data must fall back to its raster preview. */ }
    verified.set(bytes,valid);
    return valid;
}

type Node = { kind: string; name: { localName: string; namespaceUri: string }; attributes: {
    name: { localName: string; namespaceUri: string }; value: string;
}[] };

function safeIconElement(node: Node): boolean {
    if (!staticSvgElement(node.name.namespaceUri,node.name.localName)) return false;
    if (!node.attributes.every(({name,value})=>staticSvgAttribute(name.namespaceUri,name.localName,value))) return false;
    return childOoxmlElements(node, undefined, undefined).every(safeIconElement);
}

export function isWordSvgImage(source: string): boolean {
    if (!staticSvgSource(source)) return false;
    try {
        const xml = readDocxResourceInput('svg', () => parseOoxmlXml(source, 'Word SVG icon', { maxElements: 8_000, maxDepth: 64 }));
        const root = childOoxmlElements(xml, namespace, 'svg')[0] as Node | undefined;
        return Boolean(root && safeIconElement(root));
    } catch {
        return false;
    }
}

export function wordVectorIconBytes(base64: unknown): Buffer {
    if (typeof base64 !== 'string' || base64.length > Math.ceil(maximum / 3) * 4) throw new TypeError('DOCX SVG icon is too large');
    const bytes = Buffer.from(base64, 'base64');
    if (bytes.byteLength > maximum || bytes.toString('base64') !== base64) throw new TypeError('Invalid DOCX vector icon bytes');
    const source = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    if (!isWordSvgImage(source)) throw new TypeError('Choose a static SVG icon with only local graphic references');
    verified.set(bytes,true);
    return bytes;
}
