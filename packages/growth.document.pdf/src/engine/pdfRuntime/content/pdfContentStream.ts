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
import type { PdfContentAstNode, PdfContentOperatorCategory, PdfContentStreamAst, PdfContentStreamDiagnostic } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';
import { serializePdfNumber } from '@mokrew/document/pdf/syntax/pdfNumberSyntax';
import { isPdfDict, isPdfKeyword, isPdfName, isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfContentOperandError } from './pdfContentOperands.js';
const PDF_CONTENT_OPERATOR_CATEGORIES: Record<string, PdfContentOperatorCategory> = {
    q: 'graphics-state',
    Q: 'graphics-state',
    cm: 'graphics-state',
    w: 'graphics-state',
    J: 'graphics-state',
    j: 'graphics-state',
    M: 'graphics-state',
    d: 'graphics-state',
    ri: 'graphics-state',
    i: 'graphics-state',
    gs: 'graphics-state',
    m: 'path',
    l: 'path',
    c: 'path',
    v: 'path',
    y: 'path',
    h: 'path',
    re: 'path',
    S: 'path',
    s: 'path',
    f: 'path',
    F: 'path',
    'f*': 'path',
    B: 'path',
    'B*': 'path',
    b: 'path',
    'b*': 'path',
    n: 'path',
    W: 'path',
    'W*': 'path',
    CS: 'color',
    cs: 'color',
    SC: 'color',
    SCN: 'color',
    sc: 'color',
    scn: 'color',
    G: 'color',
    g: 'color',
    RG: 'color',
    rg: 'color',
    K: 'color',
    k: 'color',
    BT: 'text-state',
    ET: 'text-state',
    Tc: 'text-state',
    Tw: 'text-state',
    Tz: 'text-state',
    TL: 'text-state',
    Tf: 'text-state',
    Tr: 'text-state',
    Ts: 'text-state',
    Td: 'text-state',
    TD: 'text-state',
    Tm: 'text-state',
    'T*': 'text-state',
    Tj: 'text-showing',
    "'": 'text-showing',
    '"': 'text-showing',
    TJ: 'text-showing',
    d0: 'type3-glyph',
    d1: 'type3-glyph',
    Do: 'xobject',
    sh: 'xobject',
    BI: 'xobject',
    MP: 'marked-content',
    DP: 'marked-content',
    BMC: 'marked-content',
    BDC: 'marked-content',
    EMC: 'marked-content',
    BX: 'compatibility',
    EX: 'compatibility',
};
function normalizeInlineImageKey(key: string): string {
    const aliases: Record<string, string> = {
        BPC: 'BitsPerComponent',
        CS: 'ColorSpace',
        D: 'Decode',
        DP: 'DecodeParms',
        F: 'Filter',
        H: 'Height',
        IM: 'ImageMask',
        I: 'Interpolate',
        W: 'Width',
    };
    return aliases[key] ?? key;
}
function normalizeInlineImageName(value: PdfValue): PdfValue {
    if (!isPdfName(value)) {
        return value;
    }
    const aliases: Record<string, string> = {
        AHx: 'ASCIIHexDecode',
        A85: 'ASCII85Decode',
        LZW: 'LZWDecode',
        Fl: 'FlateDecode',
        RL: 'RunLengthDecode',
        CCF: 'CCITTFaxDecode',
        DCT: 'DCTDecode',
        RGB: 'DeviceRGB',
        G: 'DeviceGray',
        CMYK: 'DeviceCMYK',
        I: 'Indexed',
    };
    return { kind: 'name' as const, value: aliases[value.value] ?? value.value };
}
function normalizeInlineImageDict(dict: PdfDictValue): PdfDictValue {
    return {
        kind: 'dict' as const,
        entries: Object.fromEntries(Object.entries(dict.entries).map(([key, value]) => {
            const normalized = normalizeInlineImageKey(key);
            const names = normalized === 'Filter' && Array.isArray(value) ? value.map(normalizeInlineImageName)
                : normalized === 'ColorSpace' && Array.isArray(value) ? [normalizeInlineImageName(value[0] ?? null), ...value.slice(1)]
                    : normalizeInlineImageName(value);
            return [normalized, names];
        })),
    };
}
function contentOperatorCategory(operator: string): PdfContentOperatorCategory {
    return Object.hasOwn(PDF_CONTENT_OPERATOR_CATEGORIES, operator) ? PDF_CONTENT_OPERATOR_CATEGORIES[operator] ?? 'unsupported' : 'unsupported';
}
export function createPdfContentOperator(operator: string, operands: readonly PdfValue[], compatibilityDepth = 0) {
    const category = contentOperatorCategory(operator);
    const supported = category !== 'unsupported';
    const operandError = pdfContentOperandError(operator, operands);
    return {
        kind: 'operator' as const, operator, category, supported, operands,
        ...(operandError ? { operandError } : {}),
        ...(!supported && compatibilityDepth > 0 ? { ignoredInCompatibility: true } : {}),
    };
}
export function parsePdfContentStreamAst(data: Buffer | string, compatibilityDepth = 0): PdfContentStreamAst {
    const text = typeof data === 'string' ? data : Buffer.from(data.buffer, data.byteOffset, data.byteLength).toString('latin1');
    const parser = new PdfObjectParser(text);
    const nodes: PdfContentAstNode[] = [];
    const operands: PdfValue[] = [];
    let operandStart: number | null = null;
    let operandEnd = 0;
    while (!parser.eof()) {
        const tokenStart = parser.position();
        const value = parser.readValue();
        if (isPdfKeyword(value)) {
            const end = parser.position();
            const start = operandStart ?? tokenStart;
            const operator = value.value;
            const details = createPdfContentOperator(operator, operands.splice(0), compatibilityDepth);
            const { operandError } = details;
            if (operator === 'BI') {
                const inlineImage = parser.readInlineImage();
                const dict = normalizeInlineImageDict({kind:'dict', entries:inlineImage.dict.entries});
                const filter = dict.entries.Filter;
                const filters = Array.isArray(filter) ? filter : [filter];
                const invalidFilter = filters.find(value => isPdfName(value) && value.value === 'BrotliDecode');
                nodes.push({
                    ...details,
                    ...(invalidFilter ? { operandError: 'inline-image-filter' } : {}),
                    inlineImage: {
                        dict,
                        data: inlineImage.data,
                        spans: inlineImage.spans,
                    },
                    sourceSpan: { start, end: parser.position() },
                });
            }
            else {
                nodes.push({ ...details, sourceSpan: { start, end } });
            }
            if (!operandError && operator === 'BX') compatibilityDepth += 1;
            if (!operandError && operator === 'EX') compatibilityDepth = Math.max(0, compatibilityDepth - 1);
            operandStart = null;
        }
        else {
            if (operandStart === null) {
                operandStart = tokenStart;
            }
            operands.push(value);
            operandEnd = parser.position();
        }
    }
    return { kind: 'content-stream', sourceLength: text.length, nodes, trailingOperandCount: operands.length, compatibilityDepth,
        ...(operands.length && operandStart!==null ? { trailingOperands: operands, trailingSpan: { start: operandStart, end: operandEnd } } : {}) };
}
function escapePdfLiteralString(value: string): string {
    return value
        .replace(/\\/g, '\\\\')
        .replace(/\(/g, '\\(')
        .replace(/\)/g, '\\)')
        .replace(/\r/g, '\\r')
        .replace(/\n/g, '\\n');
}
function serializePdfName(value: string): string {
    return `/${value.replace(/[^A-Za-z0-9_.-]/g, (char) => `#${char.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')}`)}`;
}
function serializePdfContentValue(value: PdfValue): string {
    if (value === null)
        return 'null';
    if (typeof value === 'boolean')
        return value ? 'true' : 'false';
    if (typeof value === 'number')
        return serializePdfNumber(value);
    if (typeof value === 'string')
        return `(${escapePdfLiteralString(value)})`;
    if (isPdfName(value))
        return serializePdfName(value.value);
    if (isPdfKeyword(value))
        return value.value;
    if (Array.isArray(value))
        return `[${value.map(serializePdfContentValue).join(' ')}]`;
    if (isPdfRef(value))
        return `${value.objectNumber} ${value.generationNumber} R`;
    if (isPdfStream(value)) {
        throw new Error('PDF content stream operands cannot contain stream objects');
    }
    if (isPdfDict(value)) {
        return `<< ${Object.entries(value.entries)
            .map(([key, entry]) => `${serializePdfName(key)} ${serializePdfContentValue(entry)}`)
            .join(' ')} >>`;
    }
    return '';
}
function serializeInlineImageDict(dict: PdfDictValue): string {
    return Object.entries(dict.entries)
        .map(([key, value]) => `${serializePdfName(key)} ${serializePdfContentValue(value)}`)
        .join(' ');
}
export function serializePdfContentStreamAst(ast: PdfContentStreamAst): string {
    return serializePdfContentStreamAstToBuffer(ast).toString('latin1');
}
export function serializePdfContentAstNode(node: PdfContentAstNode): Buffer {
    if (node.operator === 'BI' && node.inlineImage) {
        const dictionary = serializeInlineImageDict(node.inlineImage.dict);
        return Buffer.concat([
            Buffer.from(`BI\n${dictionary}\nID\n`, 'latin1'),
            node.inlineImage.data,
            Buffer.from('\nEI', 'latin1'),
        ]);
    }
    return Buffer.from([...node.operands.map(serializePdfContentValue), node.operator].join(' '), 'latin1');
}
export function serializePdfContentStreamAstToBuffer(ast: PdfContentStreamAst): Buffer {
    if (ast.nodes.length === 0) {
        return Buffer.alloc(0);
    }
    return Buffer.concat(ast.nodes.flatMap((node) => [
        serializePdfContentAstNode(node),
        Buffer.from('\n', 'latin1'),
    ]));
}
export function validatePdfContentStreamAst(ast: {nodes: readonly PdfContentAstNode[]}): PdfContentStreamDiagnostic[] {
    return ast.nodes.flatMap((node) => {
        if (node.inlineImage && !node.inlineImage.spans.ei) return [{
            code: 'pdf-content.incomplete-inline-image',
            severity: 'error',
            clause: '8.9.7',
            operator: 'BI',
            message: 'Incomplete PDF inline image',
            sourceSpan: node.sourceSpan,
        }];
        const issue = node.operandError ?? (!node.supported && !node.ignoredInCompatibility ? 'unsupported-operator' : undefined);
        if (!issue) return [];
        const message = issue === 'operand-count' ? 'Incorrect PDF operand count'
            : issue === 'operand-type' ? 'Incorrect PDF operand type'
                : issue === 'operand-range' ? 'PDF operand out of range'
                : issue === 'inline-image-filter' ? 'BrotliDecode cannot be used for an inline image' : 'Unsupported PDF content stream operator';
        return [{
            code: `pdf-content.${issue}`,
            severity: 'error',
            clause: issue === 'unsupported-operator' ? '7.8.2' : issue === 'inline-image-filter' ? '8.9.7'
                : issue === 'operand-range' ? node.operator==='Tr' ? '9.3.6' : node.operator==='i' ? '10.7.2' : '8.4.3'
                : '8.2',
            operator: node.operator,
            message: `${message}: ${node.operator}`,
            sourceSpan: node.sourceSpan,
        }];
    });
}
