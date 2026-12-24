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
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { pdfTextMarkupLine } from '@mokrew/document/canvas/pdfMarkupGeometry';
export const PDF_TEXT_MARKUP_TYPES = Object.freeze(['Highlight', 'Underline', 'StrikeOut', 'Squiggly']);

type MarkupType = 'Highlight' | 'Underline' | 'StrikeOut' | 'Squiggly';
export function validatePdfTextMarkupType(value: string | undefined): asserts value is MarkupType {
    if (value !== 'Highlight' && value !== 'Underline' && value !== 'StrikeOut' && value !== 'Squiggly') {
        throw new RangeError(`PDF text-markup type must be one of ${PDF_TEXT_MARKUP_TYPES.join(', ')}`);
    }
}

export function validatePdfTextMarkupOpacity(value: number) {
    if (!Number.isFinite(value) || value < 0 || value > 1) {
        throw new RangeError('PDF opacity must be a number from 0 through 1');
    }
}

export function validatePdfTextMarkupQuadPoints(value: number[]) {
    if (!Array.isArray(value) || value.length === 0 || value.length % 8 !== 0
        || value.some((item) => !Number.isFinite(item))) {
        throw new TypeError('PDF text-markup QuadPoints must contain one or more groups of eight finite coordinates');
    }
    for (let index = 0; index < value.length; index += 8) {
        const points = value.slice(index, index + 8);
        const xs = points.filter((_, i) => i%2===0);
        const ys = points.filter((_, i) => i%2===1);
        if (Math.max(...xs) <= Math.min(...xs) || Math.max(...ys) <= Math.min(...ys)) {
            throw new RangeError('PDF text-markup quadrilaterals must have positive width and height');
        }
    }
}

export function pdfTextMarkupRect(quadPoints: number[]): [number, number, number, number] {
    const xs = quadPoints.filter((_, i) => i%2===0);
    const ys = quadPoints.filter((_, i) => i%2===1);
    return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

export function createPdfTextMarkupAppearanceStream(markupType: string, quadPoints: number[], color: number[], opacity: PdfValue) {
    validatePdfTextMarkupType(markupType);
    const [left, bottom, right, top] = pdfTextMarkupRect(quadPoints);
    const commands = ['q', '/GS0 gs'];
    if (markupType === 'Highlight') {
        commands.push(`${color.map(formatNumber).join(' ')} rg`);
        appendHighlightPaths(commands, quadPoints, left, bottom);
    }
    else {
        commands.push(`${color.map(formatNumber).join(' ')} RG`, '1 J');
        appendLineMarkupPaths(commands, markupType, quadPoints, left, bottom);
    }
    commands.push('Q');
    return pdfAuthoredContentDraft(commands.join('\n'), {
        Type: name('XObject'),
        Subtype: name('Form'),
        FormType: 1,
        BBox: [0, 0, right - left, top - bottom],
        Resources: dict({
            ExtGState: dict({
                GS0: dict({
                    Type: name('ExtGState'), ca: opacity, CA: opacity,
                    BM: name(markupType === 'Highlight' ? 'Multiply' : 'Normal'),
                }),
            }),
        }),
        // A highlighter must multiply against the existing page. An isolated
        // group would first blend it with an empty backdrop, then paint it
        // onto the page with Normal compositing.
        ...(markupType === 'Highlight' ? {} : {
            Group: dict({ S: name('Transparency'), CS: name('DeviceRGB'), I: true }),
        }),
    });
}

function appendHighlightPaths(commands: string[], quadPoints: number[], left: number, bottom: number) {
    for (let index = 0; index < quadPoints.length; index += 8) {
        const [x1, y1, x2, y2, x3, y3, x4, y4] = quadPoints.slice(index, index + 8);
        if (x1===undefined || x2===undefined || x3===undefined || x4===undefined ||
            y1===undefined || y2===undefined || y3===undefined || y4===undefined)
            throw new RangeError('Incomplete PDF text-markup rectangle');
        commands.push(
            `${formatNumber(x1 - left)} ${formatNumber(y1 - bottom)} m`,
            `${formatNumber(x2 - left)} ${formatNumber(y2 - bottom)} l`,
            `${formatNumber(x4 - left)} ${formatNumber(y4 - bottom)} l`,
            `${formatNumber(x3 - left)} ${formatNumber(y3 - bottom)} l`,
            'h', 'f',
        );
    }
}

function appendLineMarkupPaths(commands: string[], markupType: Exclude<MarkupType, 'Highlight'>, quadPoints: number[], left: number, bottom: number) {
    for (let index = 0; index < quadPoints.length; index += 8) {
        const { points, width } = pdfTextMarkupLine(markupType, quadPoints.slice(index, index + 8));
        commands.push(`${formatNumber(width)} w`);
        for (const [position, [x, y]] of points.entries()) {
            commands.push(`${formatNumber(x - left)} ${formatNumber(y - bottom)} ${position===0 ? 'm' : 'l'}`);
        }
        commands.push('S');
    }
}

function name(value: string) {
    return { kind: 'name' as const, value };
}

function dict(entries: Record<string, PdfValue>): PdfDictValue {
    return { kind: 'dict' as const, entries };
}


function formatNumber(value: number) {
    return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6)));
}
