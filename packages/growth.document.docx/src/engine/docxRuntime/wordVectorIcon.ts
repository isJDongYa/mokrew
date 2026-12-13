import { childOoxmlElements, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';

export const wordSvgMime = 'image/svg+xml';
export const wordSvgExtension = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
import { readDocxResourceInput } from './diagnostics.js';
const verified = new WeakMap<Uint8Array,boolean>();

export function isWordSvgResource(bytes: Uint8Array | undefined): boolean {
    if (!bytes || bytes.length > maximum) return false;
    const cached = verified.get(bytes);
    if (cached !== undefined) return cached;
    const valid = isWordSvgImage(new TextDecoder('utf-8').decode(bytes));
    verified.set(bytes,valid);
    return valid;
}

const namespace = 'http://www.w3.org/2000/svg';
const formats = new Set(['svg', 'g', 'defs', 'path', 'circle', 'ellipse', 'rect', 'line', 'polygon', 'polyline', 'title', 'desc',
    'clipPath', 'mask', 'pattern', 'symbol', 'marker', 'use', 'linearGradient', 'radialGradient', 'stop', 'text', 'tspan', 'metadata']);
const maximum = 2 * 1024 * 1024;
type Node = { kind: string; name: { localName: string; namespaceUri: string }; attributes: {
    name: { localName: string; namespaceUri: string }; value: string;
}[] };

function safeIconElement(node: Node): boolean {
    if (node.name.namespaceUri !== namespace || !formats.has(node.name.localName)) return false;
    for (const { name, value } of node.attributes) {
        if (/^on/iu.test(name.localName) || name.localName === 'base') return false;
        if (name.localName === 'href' && !/^#[\p{L}\p{N}_.:-]+$/u.test(value.trim())) return false;
        if (name.namespaceUri === 'http://www.w3.org/2000/xmlns/') continue;
        if (/@import|javascript:|expression\s*\(|\\|\/\*/iu.test(value)) return false;
        if (/url\s*\(/iu.test(value) && /url\s*\(/iu.test(value.replace(/url\s*\(\s*["']?#[\p{L}\p{N}_.:-]+["']?\s*\)/giu, ''))) return false;
    }
    return childOoxmlElements(node, undefined, undefined).every(safeIconElement);
}

export function isWordSvgImage(source: string, validateIcon = false): boolean {
    if (source.length > maximum || /<!DOCTYPE\b/iu.test(source)) return false;
    try {
        const xml = readDocxResourceInput('svg', () => parseOoxmlXml(source, 'Word SVG icon', { maxElements: 8_000, maxDepth: 64 }));
        const root = childOoxmlElements(xml, namespace, 'svg')[0] as Node | undefined;
        return Boolean(root && (!validateIcon || safeIconElement(root)));
    } catch {
        return false;
    }
}

export function wordVectorIconBytes(base64: unknown): Buffer {
    if (typeof base64 !== 'string' || base64.length > Math.ceil(maximum / 3) * 4) throw new TypeError('DOCX SVG icon is too large');
    const bytes = Buffer.from(base64, 'base64');
    if (bytes.byteLength > maximum || bytes.toString('base64') !== base64) throw new TypeError('Invalid DOCX vector icon bytes');
    const source = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    if (!isWordSvgImage(source, true)) throw new TypeError('Choose a static SVG icon with only local graphic references');
    verified.set(bytes,true);
    return bytes;
}
