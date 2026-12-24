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
import type { ParsedPdfFontResourceId, ParsedPdfImageResourceId } from '../pdfTypes.js';
import type { PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
export function sanitizePdfResourceToken(value: string): string {
    return value.replace(/[^A-Za-z0-9_-]+/g, '-').replace(/^-+|-+$/g, '') || 'resource';
}
export function pdfImageResourceId(name: string, pageNumber: number, ref: PdfRefValue | null): string {
    const token = sanitizePdfResourceToken(name);
    return ref
        ? `pdf-image:${ref.objectNumber}:${ref.generationNumber}:${pageNumber}:${token}`
        : `pdf-image:0:0:${pageNumber}:${token}`;
}
export const pdfInlineImageEditName = 'InlineImage';
export function pdfInlineImageResourceId(pageNumber: number, target: { streamObjectNumber: number; streamGenerationNumber: number; operatorIndex: number }) {
    return `pdf-inline-image:${target.streamObjectNumber}:${target.streamGenerationNumber}:${pageNumber}:${target.operatorIndex}`;
}
export function parsePdfInlineImageResourceId(resourceId: string) {
    const match = /^pdf-inline-image:(\d+):(\d+):(\d+):(\d+)$/u.exec(resourceId);
    if (!match) return null;
    const objectNumber=Number(match[1]), generationNumber=Number(match[2]);
    const pageNumber=Number(match[3]), operatorIndex=Number(match[4]);
    if (![objectNumber, generationNumber, pageNumber, operatorIndex].every(Number.isSafeInteger)
        || objectNumber < 1 || pageNumber < 1) return null;
    return { objectNumber, generationNumber, pageNumber, operatorIndex, name: pdfInlineImageEditName };
}
export function pdfFontResourceId(resourceName: string, ref: PdfRefValue | null): string | null {
    if (!ref) {
        return null;
    }
    return `pdf-font:${ref.objectNumber}:${ref.generationNumber}:${sanitizePdfResourceToken(resourceName)}`;
}
export function pdfFontFamilyFromResourceId(resourceId: string): string {
    return `echo-pdf-font-${sanitizePdfResourceToken(resourceId).toLowerCase()}`;
}
export function parsePdfFontResourceId(resourceId: string): ParsedPdfFontResourceId | null {
    const match = /^pdf-font:(\d+):(\d+):/.exec(resourceId);
    if (!match) {
        return null;
    }
    return {
        objectNumber: Number(match[1]),
        generationNumber: Number(match[2]),
    };
}
export function parsePdfImageResourceId(resourceId: string): ParsedPdfImageResourceId | null {
    const match = /^pdf-image:(\d+):(\d+):(\d+):(.+)$/.exec(resourceId);
    if (!match) {
        return null;
    }
    return {
        objectNumber: Number(match[1]),
        generationNumber: Number(match[2]),
        pageNumber: Number(match[3]),
        name: match[4] ?? 'image',
    };
}
