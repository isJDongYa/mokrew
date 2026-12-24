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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  HtmlNode, InlineFormat, ParsedWordAltChunkSource, WordAltChunkMaterializedBlock,
  WordAltChunkMaterializedRun, WordAltChunkSourceKind,
} from '../wordTypes.js';
import type {
  OfficeAltChunkSourceElement, OfficeAltChunkSourceNode, OfficePackage, OoxmlXmlDocument,
  OoxmlXmlElement,
} from '@mokrew/document/opc/ooxml/index';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import iconv from 'iconv-lite';
import { parse as parseHtml } from 'parse5';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';
export function parseWordAltChunkSource(pkg: OfficePackage, partPath: string): ParsedWordAltChunkSource {
    const contentType = officeContentTypeForPart(pkg, partPath) ?? 'application/octet-stream';
    const sourceKind = altChunkSourceKind(contentType);
    if (sourceKind === 'wordprocessingml' && (pkg.peekXmlTree || pkg.readXmlPart)) {
        try {
            const native = pkg.peekXmlTree?.(partPath);
            if (native) return parseWordprocessingMlAltChunk(native, contentType, pkg, partPath);
            const part = pkg.readXmlPart?.(partPath);
            if (part) return parseWordprocessingMlAltChunk(part.tree, contentType, pkg, partPath);
        } catch (error) {
            const bytes = pkg.readBuffer(partPath);
            if (!bytes) throw error;
            return retainedWordChunk(bytes, contentType, sourceKind, error);
        }
    }
    const buffer = pkg.readBuffer(partPath);
    if (!buffer)
        throw new Error(`DOCX altChunk part is missing: ${partPath}`);
    if (sourceKind === 'binary') {
        return {
            contentType,
            sourceKind,
            sourceAst: {
                kind: 'element', name: 'binary', attributes: { contentType, byteLength: String(buffer.byteLength) }, children: [],
            },
            text: '',
            materializable: false,
            materialized: [],
        };
    }
    const source = decodeAltChunkText(buffer, contentType);
    if (sourceKind === 'html' || sourceKind === 'xhtml')
        return parseHtmlAltChunk(source, contentType, sourceKind);
    if (sourceKind === 'mht')
        return parseMhtAltChunk(source, contentType);
    if (sourceKind === 'rtf')
        return parseRtfAltChunk(source, contentType);
    if (sourceKind === 'wordprocessingml') {
        try {
            return parseWordprocessingMlAltChunk(parseOoxmlXml(source, 'altChunk'), contentType, pkg, partPath);
        } catch (error) {
            return retainedWordChunk(buffer, contentType, sourceKind, error);
        }
    }
    const paragraphs = source.replace(/\r\n?/gu, '\n').split('\n').map((text) => ({
        type: 'paragraph' as const,
        runs: [{ text }],
    }));
    return {
        contentType,
        sourceKind,
        sourceAst: {
            kind: 'element', name: 'text', attributes: { contentType },
            children: [{ kind: 'text', text: source }],
        },
        text: source.replace(/\r\n?/gu, '\n'),
        materializable: true,
        materialized: paragraphs,
    };
}
function altChunkSourceKind(contentType: string): WordAltChunkSourceKind {
    const normalized = itemAt(contentType.split(';', 1), 0).trim().toLowerCase();
    if (normalized === 'text/html')
        return 'html';
    if (normalized === 'application/xhtml+xml')
        return 'xhtml';
    if (normalized === 'text/plain')
        return 'text';
    if (normalized === 'application/rtf' || normalized === 'text/rtf')
        return 'rtf';
    if (normalized === 'message/rfc822')
        return 'mht';
    if (normalized === 'application/xml'
        || normalized.includes('wordprocessingml.document.main+xml')
        || normalized.includes('word.template.main+xml')
        || normalized.includes('ms-word.document.macroenabled.main+xml')
        || normalized.includes('ms-word.template.macroenabledtemplate.main+xml'))
        return 'wordprocessingml';
    return 'binary';
}
function decodeAltChunkText(buffer: Buffer, contentType: string): string {
    const charset = /charset\s*=\s*["']?([^;"'\s]+)/iu.exec(contentType)?.[1] ?? 'utf-8';
    return iconv.decode(buffer, iconv.encodingExists(charset) ? charset : 'utf-8').replace(/^\uFEFF/u, '');
}
function officeContentTypeForPart(pkg: OfficePackage, partPath: string): string | undefined {
    const types = '[Content_Types].xml';
    if (!pkg.hasPart(types)) return undefined;
    let document = pkg.peekXmlTree?.(types) ?? pkg.readXmlPart?.(types)?.tree;
    if (!document) {
        const xml = pkg.readText(types);
        if (!xml) return undefined;
        document = parseOoxmlXml(xml, types);
    }
    const root = document.children.find(node => node.kind === 'element');
    if (!root)
        return undefined;
    const normalized = `/${partPath.replace(/^\/+|\\/gu, '')}`;
    const override = childOoxmlElements(root).find((element) => element.name.localName === 'Override' && getOoxmlAttribute(element, undefined, 'PartName') === normalized);
    if (override)
        return getOoxmlAttribute(override, undefined, 'ContentType');
    const extension = partPath.split('.').at(-1)?.toLowerCase();
    const fallback = childOoxmlElements(root).find((element) => element.name.localName === 'Default'
        && getOoxmlAttribute(element, undefined, 'Extension')?.toLowerCase() === extension);
    return getOoxmlAttribute(fallback, undefined, 'ContentType');
}
function parseHtmlAltChunk(source: string, contentType: string, sourceKind: 'html' | 'xhtml' = 'html'): ParsedWordAltChunkSource {
    const document = parseHtml(source);
    const sourceAst = htmlSourceElement(document);
    const body = findHtmlElement(document, 'body') ?? document;
    const materialized = materializeHtmlChildren(body.childNodes ?? []);
    return {
        contentType,
        sourceKind,
        sourceAst,
        text: normalizeAltChunkText(altChunkAstText(sourceAst)),
        materializable: true,
        materialized,
    };
}
function htmlSourceElement(node: HtmlNode): OfficeAltChunkSourceElement {
    return {
        kind: 'element',
        name: node.tagName ?? node.nodeName,
        ...(node.namespaceURI ? { namespaceUri: node.namespaceURI } : {}),
        attributes: Object.fromEntries((node.attrs ?? []).map(({ name, value }) => [name, value])),
        children: (node.childNodes ?? []).flatMap<OfficeAltChunkSourceNode>((child) => {
            if (child.nodeName === '#text')
                return child.value ? [{ kind: 'text', text: child.value }] : [];
            if (child.nodeName.startsWith('#')) {
                return (child.childNodes ?? []).flatMap<OfficeAltChunkSourceNode>((grandchild) => grandchild.nodeName === '#text'
                    ? grandchild.value ? [{ kind: 'text', text: grandchild.value }] : []
                    : [htmlSourceElement(grandchild)]);
            }
            return [htmlSourceElement(child)];
        }),
    };
}
function findHtmlElement(node: HtmlNode, name: string): HtmlNode | undefined {
    if (node.tagName?.toLowerCase() === name)
        return node;
    for (const child of node.childNodes ?? []) {
        const found = findHtmlElement(child, name);
        if (found)
            return found;
    }
    return undefined;
}
function materializeHtmlChildren(nodes: readonly HtmlNode[]): WordAltChunkMaterializedBlock[] {
    const output: WordAltChunkMaterializedBlock[] = [];
    for (const node of nodes) {
        const name = node.tagName?.toLowerCase();
        if (!name)
            continue;
        if (/^h[1-6]$/u.test(name)) {
            output.push({ type: 'paragraph', styleId: `Heading${name.slice(1)}`, runs: htmlInlineRuns(node.childNodes ?? []) });
        }
        else if (name === 'p' || name === 'address' || name === 'blockquote' || name === 'pre') {
            output.push({ type: 'paragraph', runs: htmlInlineRuns(node.childNodes ?? []) });
        }
        else if (name === 'ul' || name === 'ol') {
            for (const child of node.childNodes ?? []) {
                if (child.tagName?.toLowerCase() !== 'li')
                    continue;
                output.push({ type: 'paragraph', listType: name === 'ul' ? 'bullet' : 'number', runs: htmlInlineRuns(child.childNodes ?? []) });
                output.push(...materializeHtmlChildren((child.childNodes ?? []).filter((nested) => ['ul', 'ol'].includes(nested.tagName?.toLowerCase() ?? ''))));
            }
        }
        else if (name === 'table') {
            const rows = htmlDescendants(node, 'tr').map((row) => (row.childNodes ?? []).filter((cell) => ['td', 'th'].includes(cell.tagName?.toLowerCase() ?? ''))
                .map((cell) => htmlInlineRuns(cell.childNodes ?? [])));
            if (rows.length > 0 && rows.some((row) => row.length > 0))
                output.push({ type: 'table', rows });
        }
        else if (!['script', 'style', 'head', 'template'].includes(name)) {
            output.push(...materializeHtmlChildren(node.childNodes ?? []));
        }
    }
    return output;
}
function htmlInlineRuns(nodes: readonly HtmlNode[], format: InlineFormat = {}): WordAltChunkMaterializedRun[] {
    const output: WordAltChunkMaterializedRun[] = [];
    for (const node of nodes) {
        if (node.nodeName === '#text') {
            if (node.value)
                pushMaterializedRun(output, node.value.replace(/\s+/gu, ' '), format);
            continue;
        }
        const name = node.tagName?.toLowerCase();
        if (!name || ['script', 'style'].includes(name))
            continue;
        if (name === 'br') {
            pushMaterializedRun(output, '\n', format);
            continue;
        }
        const style = htmlAttribute(node, 'style')?.toLowerCase() ?? '';
        const next: InlineFormat = {
            ...format,
            ...(['b', 'strong'].includes(name) || /font-weight\s*:\s*(?:bold|[6-9]00)/u.test(style) ? { bold: true } : {}),
            ...(['i', 'em', 'cite'].includes(name) || /font-style\s*:\s*italic/u.test(style) ? { italic: true } : {}),
            ...(name === 'u' || /text-decoration[^;]*underline/u.test(style) ? { underline: true } : {}),
            ...(['s', 'strike', 'del'].includes(name) || /text-decoration[^;]*line-through/u.test(style) ? { strike: true } : {}),
            ...(name === 'a' && htmlAttribute(node, 'href') ? { ...optionalField('href', htmlAttribute(node, 'href')) } : {}),
        };
        if (name === 'img') {
            const alt = htmlAttribute(node, 'alt');
            if (alt)
                pushMaterializedRun(output, alt, next);
        }
        else {
            for (const run of htmlInlineRuns(node.childNodes ?? [], next))
                pushMaterializedRun(output, run.text, run);
        }
    }
    trimMaterializedRuns(output);
    return output;
}
function pushMaterializedRun(output: WordAltChunkMaterializedRun[], text: string, format: InlineFormat): void {
    if (!text)
        return;
    const previous = output.at(-1);
    if (previous && sameInlineFormat(previous, format)) {
        output[output.length - 1] = { ...previous, text: previous.text + text };
    }
    else {
        output.push({ text, ...format });
    }
}
function sameInlineFormat(left: InlineFormat, right: InlineFormat): boolean {
    return left.bold === right.bold && left.italic === right.italic && left.underline === right.underline
        && left.strike === right.strike && left.href === right.href;
}
function trimMaterializedRuns(runs: WordAltChunkMaterializedRun[]): void {
    if (runs.length === 0)
        return;
    runs[0] = { ...runs[0], text: itemAt(runs, 0).text.replace(/^\s+/u, '') };
    const last = itemAt(runs, runs.length - 1);
    runs[runs.length - 1] = { ...last, text: last.text.replace(/\s+$/u, '') };
    for (let index = runs.length - 1; index >= 0; index -= 1)
        if (!itemAt(runs, index).text)
            runs.splice(index, 1);
}
function htmlAttribute(node: HtmlNode, name: string): string | undefined {
    return node.attrs?.find((attribute) => attribute.name.toLowerCase() === name)?.value;
}
function htmlDescendants(node: HtmlNode, name: string): HtmlNode[] {
    return (node.childNodes ?? []).flatMap((child) => [
        ...(child.tagName?.toLowerCase() === name ? [child] : []),
        ...htmlDescendants(child, name),
    ]);
}
function parseMhtAltChunk(source: string, contentType: string): ParsedWordAltChunkSource {
    const boundary = /boundary\s*=\s*(?:"([^"]+)"|([^;\r\n]+))/iu.exec(source)?.slice(1).find(Boolean)?.trim();
    const parts = boundary ? source.split(`--${boundary}`).slice(1) : [source];
    for (const part of parts) {
        const split = /\r?\n\r?\n/u.exec(part);
        if (!split)
            continue;
        const headers = part.slice(0, split.index);
        const body = part.slice(split.index + split[0].length).replace(/\r?\n--$/u, '');
        const type = /content-type\s*:\s*([^;\r\n]+)/iu.exec(headers)?.[1]?.trim().toLowerCase();
        if (type !== 'text/html' && type !== 'application/xhtml+xml' && type !== 'text/plain')
            continue;
        const transfer = /content-transfer-encoding\s*:\s*([^\r\n]+)/iu.exec(headers)?.[1]?.trim().toLowerCase();
        const decoded = transfer === 'base64'
            ? Buffer.from(body.replace(/\s+/gu, ''), 'base64').toString('utf8')
            : transfer === 'quoted-printable'
                ? decodeQuotedPrintable(body)
                : body;
        if (type === 'text/plain') {
            const parsed = parseWordAltChunkPlain(decoded, contentType, 'mht');
            return parsed;
        }
        const parsed = parseHtmlAltChunk(decoded, contentType, 'html');
        return { ...parsed, sourceKind: 'mht', sourceAst: {
                kind: 'element', name: 'mht', attributes: { contentType }, children: [parsed.sourceAst],
            } };
    }
    return { contentType, sourceKind: 'mht', sourceAst: { kind: 'element', name: 'mht', attributes: {}, children: [] }, text: '', materializable: false, materialized: [] };
}
function parseWordAltChunkPlain(source: string, contentType: string, sourceKind: 'text' | 'mht'): ParsedWordAltChunkSource {
    const text = source.replace(/\r\n?/gu, '\n');
    return {
        contentType, sourceKind,
        sourceAst: { kind: 'element', name: sourceKind, attributes: { contentType }, children: [{ kind: 'text', text }] },
        text,
        materializable: true,
        materialized: text.split('\n').map((line) => ({ type: 'paragraph', runs: [{ text: line }] })),
    };
}
function decodeQuotedPrintable(source: string): string {
    const unfolded = source.replace(/=\r?\n/gu, '');
    const bytes: number[] = [];
    for (let index = 0; index < unfolded.length; index += 1) {
        if (unfolded[index] === '=' && /^[0-9A-F]{2}$/iu.test(unfolded.slice(index + 1, index + 3))) {
            bytes.push(Number.parseInt(unfolded.slice(index + 1, index + 3), 16));
            index += 2;
        }
        else {
            bytes.push(...Buffer.from(unfolded.charAt(index), 'utf8'));
        }
    }
    return Buffer.from(bytes).toString('utf8');
}
function parseRtfAltChunk(source: string, contentType: string): ParsedWordAltChunkSource {
    const paragraphs: Array<{ type: 'paragraph'; runs: WordAltChunkMaterializedRun[] }> = [{ type: 'paragraph', runs: [] }];
    const stack: Array<InlineFormat & { skip?: boolean }> = [];
    let format: InlineFormat & { skip?: boolean } = {};
    const append = (text: string) => {
        if (!format.skip)
            pushMaterializedRun(itemAt(paragraphs, paragraphs.length - 1).runs, text, format);
    };
    const control = /\\([a-zA-Z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z'])|([{}])|([^\\{}]+)/gu;
    let match: RegExpExecArray | null;
    while ((match = control.exec(source))) {
        if (match[5] === '{')
            stack.push({ ...format });
        else if (match[5] === '}')
            format = stack.pop() ?? {};
        else if (match[3])
            append(iconv.decode(Buffer.from([Number.parseInt(match[3], 16)]), 'windows-1252'));
        else if (match[4])
            append(match[4] === '~' ? '\u00A0' : match[4] === '-' ? '\u00AD' : match[4]);
        else if (match[6])
            append(match[6]);
        else if (match[1]) {
            const name = match[1].toLowerCase();
            const parameter = match[2] === undefined ? 1 : Number(match[2]);
            if (name === 'b')
                format = { ...format, bold: parameter !== 0 };
            else if (name === 'i')
                format = { ...format, italic: parameter !== 0 };
            else if (name === 'ul')
                format = { ...format, underline: parameter !== 0 };
            else if (name === 'ulnone')
                format = { ...format, underline: false };
            else if (name === 'strike')
                format = { ...format, strike: parameter !== 0 };
            else if (name === 'par')
                paragraphs.push({ type: 'paragraph', runs: [] });
            else if (name === 'line')
                append('\n');
            else if (name === 'tab')
                append('\t');
            else if (name === 'u' && match[2] !== undefined)
                append(String.fromCodePoint(parameter < 0 ? parameter + 65_536 : parameter));
            else if (['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object'].includes(name))
                format = { ...format, skip: true };
        }
    }
    for (const paragraph of paragraphs)
        trimMaterializedRuns(paragraph.runs);
    const materialized = paragraphs.filter(({ runs }) => runs.length > 0);
    const text = materialized.map(({ runs }) => runs.map((run) => run.text).join('')).join('\n');
    return {
        contentType, sourceKind: 'rtf',
        sourceAst: { kind: 'element', name: 'rtf', attributes: { contentType }, children: [{ kind: 'text', text }] },
        text, materializable: true, materialized,
    };
}
function retainedWordChunk(buffer: Buffer, contentType: string, sourceKind: WordAltChunkSourceKind, error: unknown): ParsedWordAltChunkSource {
    return {
    contentType,
    sourceKind,
    sourceAst: { kind: 'element', name: 'retained', attributes: { contentType, byteLength: String(buffer.byteLength) }, children: [] },
    text: '',
    materializable: false,
    materialized: [],
    recovery: { state: 'source-retained', detail: error instanceof Error ? error.message : String(error) },
};
}
function parseWordprocessingMlAltChunk(document: OoxmlXmlDocument, contentType: string, pkg: OfficePackage, partPath: string): ParsedWordAltChunkSource {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root)
        throw new Error('DOCX WordprocessingML altChunk root is missing');
    const body = isWordElement(root,'body') ? root : isWordElement(root,'document') && findWordDescendant(root, 'body');
    if (!body) throw new Error('DOCX WordprocessingML altChunk body is missing');
    const links = parseRelationships(pkg, partPath);
    let materializable = true;
    function href(id: string) {
        const link = links.get(id);
        if (!link || ![OOXML_NAMESPACE.relationshipAttributes,OOXML_NAMESPACE.strictRelationshipAttributes]
            .some(base => link.type === base + '/hyperlink')) throw new Error('DOCX altChunk hyperlink is unresolved: '+id);
        // The part is the base URI. An internal package target cannot be
        // flattened into an external link when replacing the chunk.
        if (link.targetMode !== 'External') {
            const path = itemAt(link.target.split(/[?#]/u,1), 0);
            if (!pkg.hasPart(path)) throw new Error('DOCX altChunk hyperlink target is missing: '+id);
            materializable = false;
        }
        return link.target;
    }
    const materialized = childOoxmlElements(body).flatMap<WordAltChunkMaterializedBlock>((element) => {
        if (isWordElement(element, 'p'))
            return [{ type: 'paragraph', runs: wordMlRuns(element, href) }];
        if (isWordElement(element, 'tbl')) {
            const rows = childOoxmlElements(element).filter((row) => isWordElement(row, 'tr')).map((row) => childOoxmlElements(row).filter((cell) => isWordElement(cell, 'tc')).map((cell) => wordMlRuns(cell, href)));
            return [{ type: 'table', rows }];
        }
        return [];
    });
    const sourceAst = wordMlSourceElement(root);
    return {
        contentType, sourceKind: 'wordprocessingml', sourceAst,
        text: materialized.map((block) => block.type === 'paragraph'
            ? block.runs.map(({ text }) => text).join('')
            : block.rows.flatMap((row) => row.map((cell) => cell.map(({ text }) => text).join(''))).join('\t')).join('\n'),
        materializable, materialized,
    };
}
function wordMlRuns(parent: OoxmlXmlElement, href: (id:string) => string): WordAltChunkMaterializedRun[] {
    const output: WordAltChunkMaterializedRun[] = [];
    const visit = (element: OoxmlXmlElement, format: InlineFormat) => {
        if (isWordElement(element, 'hyperlink')) {
            const anchor = getOoxmlAttribute(element, element.name.namespaceUri, 'anchor');
            const id = getOoxmlAttribute(element, OOXML_NAMESPACE.relationshipAttributes, 'id')
                ?? getOoxmlAttribute(element, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
            const target = id ? href(id) : anchor ? '#' + anchor : undefined;
            for (const child of childOoxmlElements(element))
                visit(child, { ...format, ...(target ? { href:target } : {}) });
            return;
        }
        if (isWordElement(element, 'r')) {
            const properties = childOoxmlElements(element).find((child) => isWordElement(child, 'rPr'));
            const runFormat = {
                ...format,
                ...(properties && findWordDescendant(properties, 'b') ? { bold: wordToggle(findWordDescendant(properties, 'b')) } : {}),
                ...(properties && findWordDescendant(properties, 'i') ? { italic: wordToggle(findWordDescendant(properties, 'i')) } : {}),
                ...(properties && findWordDescendant(properties, 'u') ? { underline: getOoxmlAttribute(findWordDescendant(properties, 'u'), element.name.namespaceUri, 'val') !== 'none' } : {}),
                ...(properties && findWordDescendant(properties, 'strike') ? { strike: wordToggle(findWordDescendant(properties, 'strike')) } : {}),
            };
            for (const child of childOoxmlElements(element)) {
                if (isWordElement(child, 't') || isWordElement(child, 'delText'))
                    pushMaterializedRun(output, xmlElementText(child), runFormat);
                else if (isWordElement(child, 'tab'))
                    pushMaterializedRun(output, '\t', runFormat);
                else if (isWordElement(child, 'br') || isWordElement(child, 'cr'))
                    pushMaterializedRun(output, '\n', runFormat);
            }
            return;
        }
        for (const child of childOoxmlElements(element))
            visit(child, format);
    };
    visit(parent, {});
    return output;
}
function wordMlSourceElement(element: OoxmlXmlElement): OfficeAltChunkSourceElement {
    return {
        kind: 'element', name: element.name.localName, namespaceUri: element.name.namespaceUri,
        attributes: Object.fromEntries(element.attributes.map((attribute) => [attribute.name.qualifiedName, attribute.value])),
        children: element.children.flatMap<OfficeAltChunkSourceNode>((child) => {
            if (child.kind === 'element')
                return [wordMlSourceElement(child)];
            if (child.kind === 'text' || child.kind === 'cdata')
                return [{ kind: 'text', text: child.value }];
            return [];
        }),
    };
}
function findWordDescendant(element: OoxmlXmlElement, name: string): OoxmlXmlElement | undefined {
    if (isWordElement(element, name))
        return element;
    for (const child of childOoxmlElements(element)) {
        const found = findWordDescendant(child, name);
        if (found)
            return found;
    }
    return undefined;
}
function isWordElement(element: OoxmlXmlElement, name: string): boolean {
    return (element.name.namespaceUri === OOXML_NAMESPACE.wordprocessingml
        || element.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml)
        && element.name.localName === name;
}
function wordToggle(element: OoxmlXmlElement | undefined): boolean {
    const value = element && getOoxmlAttribute(element, element.name.namespaceUri, 'val')?.toLowerCase();
    return value === undefined || !['0', 'false', 'off'].includes(value);
}
function xmlElementText(element: OoxmlXmlElement): string {
    return element.children.map((node) => node.kind === 'text' || node.kind === 'cdata'
        ? node.value
        : node.kind === 'element' ? xmlElementText(node) : '').join('');
}
function altChunkAstText(node: OfficeAltChunkSourceNode): string {
    if (node.kind === 'text')
        return node.text;
    const own = node.children.map(altChunkAstText).join('');
    return ['address', 'blockquote', 'br', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'p', 'pre', 'tr'].includes(node.name.toLowerCase())
        ? `${own}\n`
        : own;
}
function normalizeAltChunkText(value: string): string {
    return value.replace(/[\t ]+/gu, ' ').replace(/ *\n */gu, '\n').replace(/\n{3,}/gu, '\n\n').trim();
}
