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
import type { PdfDictValue, PdfSourceSpan, PdfValue } from '../valueTypes.js';
import { isPdfDelimiter, isPdfWhitespace } from './pdfObjectParserChars.js';
import { readPdfHexString, readPdfKeyword, readPdfLiteralString, readPdfName, readPdfNumber, } from './pdfObjectParserStrings.js';
import { isPdfKeyword, isPdfName, } from '../pdfValues.js';
import { findPdfInlineImageBoundary } from './pdfInlineImageBoundary.js';
import { PdfSyntaxError } from '../pdfSyntaxError.js';

function setEntry(entries: Record<string, PdfValue>, name: string, value: PdfValue) {
    if (name === '__proto__') {
        Object.defineProperty(entries, name, { value, enumerable: true, configurable: true, writable: true });
    } else entries[name] = value;
}

export class PdfObjectParser {
    text;
    index;
    baseOffset;
    maxDepth;
    depth = 0;
    locations?: { kind: string; span: PdfSourceSpan; raw?: string }[];
    commentStarts?: Set<number>;
    duplicateKeys?: { key: string; firstOffset: number; offset: number }[];
    constructor(text: string, index = 0, options: { baseOffset?: number; maxDepth?: number; trackSource?: boolean } = {}) {
        this.text = text;
        this.index = index;
        this.baseOffset = options.baseOffset ?? 0;
        this.maxDepth = options.maxDepth ?? 128;
        if (options.trackSource) {
            this.locations = [];
            this.commentStarts = new Set<number>();
        }
    }
    position() {
        return this.index;
    }
    eof() {
        this.skipTrivia();
        return this.index >= this.text.length;
    }
    readValue(): PdfValue {
        this.skipTrivia();
        const start = this.index;
        if (this.depth >= this.maxDepth) {
            throw this.syntaxError('PDF object nesting exceeds the resource budget', 'depth-limit');
        }
        this.depth += 1;
        try {
            const value = this.readValueToken();
            if (this.locations) this.recordValue(start, value);
            return value;
        }
        catch (error) {
            if (error instanceof PdfSyntaxError) throw error;
            throw this.syntaxError(error instanceof Error ? error.message : String(error));
        }
        finally {
            this.depth -= 1;
        }
    }
    readValueToken(): PdfValue {
        const char = this.text[this.index];
        if (!char) {
            throw this.syntaxError('PDF object token expected', 'unexpected-end');
        }
        if (char === '<' && this.text[this.index + 1] === '<') {
            return this.readDict();
        }
        if (char === '[') {
            return this.readArray();
        }
        if (char === '(') {
            return this.readLiteralString();
        }
        if (char === '<') {
            return this.readHexString();
        }
        if (char === '/') {
            return this.readName();
        }
        if (char === '+' || char === '-' || char === '.' || /\d/.test(char)) {
            return this.readNumberOrRef();
        }
        return this.readKeyword();
    }
    syntaxError(message: string, code?: PdfSyntaxError['code']) {
        return new PdfSyntaxError(message, this.baseOffset + this.index, code);
    }
    sourceSpan(start: number, end: number) {
        return { startOffset: this.baseOffset + start, endOffset: this.baseOffset + end };
    }
    recordValue(start: number, value: PdfValue) {
        const first = this.text[start];
        const raw = typeof value === 'number' ? this.text.slice(start, this.index) : undefined;
        const kind = typeof value === 'number' ? (raw?.includes('.') ? 'real' : 'integer')
            : Array.isArray(value) ? 'array'
                : value === null ? 'null'
                    : typeof value === 'boolean' ? 'boolean'
                        : typeof value === 'string' ? (first === '(' ? 'literal-string' : 'hex-string')
                            : value.kind;
        this.locations?.push({ kind, span: this.sourceSpan(start, this.index), ...(raw !== undefined ? { raw } : {}) });
    }
    sourceLocations() {
        return this.locations?.sort((a, b) => a.span.startOffset - b.span.startOffset
            || b.span.endOffset - a.span.endOffset) ?? [];
    }
    readInlineImage() {
        const entries: Record<string, PdfValue> = {};
        this.skipTrivia();
        const dictionaryStart = this.index;
        let idStart: number | undefined;
        while (this.index < this.text.length) {
            this.skipTrivia();
            const keyStart = this.index;
            const key = this.readValue();
            if (isPdfKeyword(key) && key.value === 'ID') {
                idStart = keyStart;
                break;
            }
            if (!isPdfName(key)) {
                break;
            }
            setEntry(entries, key.value, this.readValue());
        }
        const idEnd = this.index;
        if (this.text[this.index] === '\r' && this.text[this.index + 1] === '\n') {
            this.index += 2;
        }
        else if (isPdfWhitespace(this.text[this.index] ?? '')) {
            this.index += 1;
        }
        const dataStart = this.index;
        const boundary = idStart === undefined ? undefined : findPdfInlineImageBoundary(this.text, dataStart, entries);
        const dataEnd = boundary?.dataEnd ?? this.text.length;
        this.index = boundary ? boundary.endOperator + 2 : this.text.length;
        return {
            dict: { kind: 'dict', entries },
            data: Buffer.from(this.text.slice(dataStart, dataEnd), 'latin1'),
            spans: {
                dictionary: { start: dictionaryStart, end: idStart ?? idEnd },
                data: { start: dataStart, end: dataEnd },
                ...(idStart !== undefined ? { id: { start: idStart, end: idEnd } } : {}),
                ...(boundary ? { ei: { start: boundary.endOperator, end: boundary.endOperator + 2 } } : {}),
            },
        };
    }
    skipTrivia() {
        while (this.index < this.text.length) {
            const char = itemAt(this.text, this.index);
            if (isPdfWhitespace(char)) {
                this.index += 1;
                continue;
            }
            if (char === '%') {
                const start = this.index;
                while (this.index < this.text.length && this.text[this.index] !== '\n' && this.text[this.index] !== '\r') {
                    this.index += 1;
                }
                if (this.locations && this.commentStarts && !this.commentStarts.has(start)) {
                    this.commentStarts.add(start);
                    this.locations.push({ kind: 'comment', span: this.sourceSpan(start, this.index) });
                }
                continue;
            }
            break;
        }
    }
    readDict(): PdfDictValue {
        this.index += 2;
        const entries: Record<string, PdfValue> = {};
        const positions = new Map<string, number>();
        while (this.index < this.text.length) {
            this.skipTrivia();
            if (this.text[this.index] === '>' && this.text[this.index + 1] === '>') {
                this.index += 2;
                return { kind: 'dict', entries };
            }
            const keyStart = this.index;
            const key = this.readValue();
            if (isPdfKeyword(key) && (key.value === 'endobj' || key.value === 'endstream')) {
                throw new Error('PDF dictionary must terminate with >>');
            }
            if (!isPdfName(key)) {
                throw new Error('PDF dictionary keys must be names');
            }
            // Names are compared after decoding #xx escapes. Retain both
            // offsets even when the caller did not request the full token log.
            const previous = positions.get(key.value);
            if (previous !== undefined) {
                (this.duplicateKeys ??= []).push({
                    key:key.value, firstOffset:this.baseOffset + previous,
                    offset:this.baseOffset + keyStart,
                });
            } else positions.set(key.value, keyStart);
            setEntry(entries, key.value, this.readValue());
        }
        throw this.syntaxError('PDF dictionary must terminate with >>', 'unexpected-end');
    }
    readArray(): PdfValue[] {
        this.index += 1;
        const items: PdfValue[] = [];
        while (this.index < this.text.length) {
            this.skipTrivia();
            if (this.text[this.index] === ']') {
                this.index += 1;
                return items;
            }
            items.push(this.readValue());
        }
        throw this.syntaxError('PDF array must terminate with ]', 'unexpected-end');
    }
    readLiteralString() {
        const token = readPdfLiteralString(this.text, this.index, this.baseOffset);
        this.index = token.nextIndex;
        return token.value;
    }
    readHexString() {
        const token = readPdfHexString(this.text, this.index, this.baseOffset);
        this.index = token.nextIndex;
        return token.value;
    }
    readName() {
        const token = readPdfName(this.text, this.index);
        this.index = token.nextIndex;
        return token.value;
    }
    readNumberOrRef() {
        const first = readPdfNumber(this.text, this.index);
        const afterFirst = first.nextIndex;
        this.index = afterFirst;
        this.skipTrivia();
        if (!(/^\d+$/u.test(first.raw) && Number.isSafeInteger(first.value) && /\d/.test(this.text[this.index] ?? ''))) {
            this.index = afterFirst;
            return first.value;
        }
        const second = readPdfNumber(this.text, this.index);
        this.index = second.nextIndex;
        this.skipTrivia();
        if (/^\d+$/u.test(second.raw) && Number.isSafeInteger(second.value) && second.value <= 65535
            && this.text[this.index] === 'R' && isPdfDelimiter(this.text[this.index + 1] ?? ' ')) {
            this.index += 1;
            return { kind: 'ref' as const, objectNumber: first.value, generationNumber: second.value };
        }
        this.index = afterFirst;
        return first.value;
    }
    readKeyword() {
        const token = readPdfKeyword(this.text, this.index);
        this.index = token.nextIndex;
        return token.value;
    }
}
