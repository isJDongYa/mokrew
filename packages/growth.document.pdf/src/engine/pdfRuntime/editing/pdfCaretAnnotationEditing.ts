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
import { type Caret, annotationRectangle, rgb } from './pdfAnnotationCommands.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { validatePdfTextString } from './pdfEditingValidation.js';

export const PDF_CARET_SYMBOLS = Object.freeze(['None', 'P']);

export function validatePdfCaretAnnotationCommand(command: Caret, { update = false } = {}) {
    const geometry = ['x', 'y', 'width', 'height'] as const;
    const hasGeometry = geometry.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometry.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF Caret annotation geometry requires finite x, y, width, and height');
        }
        if ((command.width ?? 0) <= 0 || (command.height ?? 0) <= 0) throw new RangeError('PDF Caret annotation size must be positive');
    }
    if (!update || command.symbol !== undefined) validateCaretSymbol(command.symbol);
    if (command.text !== undefined && typeof command.text !== 'string') throw new TypeError('PDF Caret annotation text must be a string');
    if (command.text !== undefined) validatePdfTextString(command.text);
    if (command.color !== undefined) validateRgb(command.color);
    if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF Caret annotation opacity must be from 0 through 1');
    }
    if (update && !hasGeometry && command.symbol === undefined && command.text === undefined
        && command.color === undefined && command.opacity === undefined) {
        throw new TypeError('PDF Caret update must change geometry, symbol, text, color, or opacity');
    }
}

export function pdfCaretAnnotationStyle(command: Caret, entries: Record<string, PdfValue> = {}) {
    const rect = annotationRectangle(command, entries.Rect, 'Caret');
    const symbol = command.symbol ?? (isPdfName(entries.Sy) ? entries.Sy.value : 'None');
    validateCaretSymbol(symbol);
    return Object.freeze({
        rect, symbol,
        text: command.text ?? (typeof entries.Contents === 'string' ? entries.Contents : ''),
        color: command.color ?? rgb(entries.C, [0.2, 0.35, 0.85]),
        opacity: command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 1),
    });
}

export function createPdfCaretAnnotationAppearanceStream(style: ReturnType<typeof pdfCaretAnnotationStyle>) {
    const width = style.rect[2] - style.rect[0];
    const height = style.rect[3] - style.rect[1];
    const color = style.color.map(formatNumber).join(' ');
    const left = width * 0.16; const middle = width * 0.5; const right = width * 0.84;
    const bottom = height * 0.25; const top = height * 0.78;
    const commands = [
        'q', '/GS0 gs', `${color} RG`, '2 w', '1 J', '1 j',
        `${formatNumber(left)} ${formatNumber(bottom)} m`, `${formatNumber(middle)} ${formatNumber(top)} l`,
        `${formatNumber(right)} ${formatNumber(bottom)} l`, 'S',
    ];
    if (style.symbol === 'P') {
        const fontSize = Math.max(6, Math.min(width, height) * 0.32);
        commands.push('BT', `/HelvB ${formatNumber(fontSize)} Tf`, `${color} rg`,
            `1 0 0 1 ${formatNumber(width * 0.62)} ${formatNumber(height * 0.56)} Tm`, '(P) Tj', 'ET');
    }
    commands.push('Q');
    return pdfAuthoredContentDraft(commands.join('\n'), {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1, BBox: [0, 0, width, height],
        Resources: dict({
            Font: dict({ HelvB: dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica-Bold'), Encoding: name('WinAnsiEncoding') }) }),
            ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), CA: style.opacity, ca: style.opacity }) }),
        }),
    });
}

function validateCaretSymbol(value: string | undefined) {
    if (!value || !PDF_CARET_SYMBOLS.includes(value)) throw new RangeError('PDF Caret symbol must be None or P');
}
function validateRgb(value: number[]) {
    if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError('PDF Caret annotation color must contain three numbers from 0 through 1');
    }
}
function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
