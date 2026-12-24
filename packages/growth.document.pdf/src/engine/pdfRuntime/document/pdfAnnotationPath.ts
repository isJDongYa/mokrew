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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';

const pathSubtypes = new Set(['Ink', 'Polygon', 'PolyLine']);

export function supportsPdfAnnotationPath(document: Parameters<typeof effectivePdfVersion>[0], subtype: string) {
    const majorVersion = Number(effectivePdfVersion(document)?.split('.')[0]);
    return majorVersion >= 2 && pathSubtypes.has(subtype);
}

export function readPdfAnnotationPath(value: PdfValue | undefined, resolve: (value: PdfValue | undefined) => PdfValue | undefined = value => value): number[][] | undefined {
    const entries = resolve(value);
    if (!Array.isArray(entries) || entries.length < 2) return;
    const path: number[][] = [];
    for (const [index, entry] of entries.entries()) {
        const coordinates = resolve(entry);
        if (!Array.isArray(coordinates) || (coordinates.length !== 2 && (index === 0 || coordinates.length !== 6))) return;
        const points = coordinates.map(resolve);
        if (!points.every((point): point is number => typeof point === 'number' && Number.isFinite(point))) return;
        path.push(points);
    }
    return path;
}

export function pdfAnnotationPathCommands(path: number[][], left: number, bottom: number, format: (value: number) => string) {
    return path.map((segment, index) => {
        const operands = segment.map((value, coordinate) => format(value - (coordinate % 2 === 0 ? left : bottom)));
        const operator = index === 0 ? 'm' : segment.length === 6 ? 'c' : 'l';
        return operands.join(' ') + ' ' + operator;
    });
}
