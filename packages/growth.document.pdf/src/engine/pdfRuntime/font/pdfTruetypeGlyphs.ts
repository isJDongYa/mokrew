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
import type { PdfGlyphContours, PdfGlyphPoint, PdfTrueTypePathCommand } from '../pdfTypes.js';
import { readPdfFixed2Dot14, readPdfInt16, readPdfUInt16, } from './pdfTruetypeReader.js';
const ARG_1_AND_2_ARE_WORDS = 0x0001;
const ARGS_ARE_XY_VALUES = 0x0002;
const WE_HAVE_A_SCALE = 0x0008;
const MORE_COMPONENTS = 0x0020;
const WE_HAVE_AN_X_AND_Y_SCALE = 0x0040;
const WE_HAVE_A_TWO_BY_TWO = 0x0080;
const WE_HAVE_INSTRUCTIONS = 0x0100;
function midpoint(left: PdfGlyphPoint, right: PdfGlyphPoint): PdfGlyphPoint {
    return {
        x: (left.x + right.x) / 2,
        y: (left.y + right.y) / 2,
        onCurve: true,
    };
}
function appendQuadratic(commands: PdfTrueTypePathCommand[], start: PdfGlyphPoint, control: PdfGlyphPoint, end: PdfGlyphPoint): void {
    commands.push({
        type: 'curveTo',
        x1: start.x + ((2 / 3) * (control.x - start.x)),
        y1: start.y + ((2 / 3) * (control.y - start.y)),
        x2: end.x + ((2 / 3) * (control.x - end.x)),
        y2: end.y + ((2 / 3) * (control.y - end.y)),
        x3: end.x,
        y3: end.y,
    });
}
function contourToPath(contour: PdfGlyphPoint[]): PdfTrueTypePathCommand[] {
    if (contour.length === 0) {
        return [];
    }
    const commands: PdfTrueTypePathCommand[] = [];
    const first = itemAt(contour, 0);
    const last = itemAt(contour, contour.length - 1);
    let start: PdfGlyphPoint;
    let index = 0;
    if (first.onCurve) {
        start = first;
        index = 1;
    }
    else if (last.onCurve) {
        start = last;
        index = 0;
    }
    else {
        start = midpoint(last, first);
        index = 0;
    }
    commands.push({ type: 'moveTo', x: start.x, y: start.y });
    let current = start;
    let processed = 0;
    while (processed < contour.length) {
        const point = itemAt(contour, index % contour.length);
        if (point.onCurve) {
            commands.push({ type: 'lineTo', x: point.x, y: point.y });
            current = point;
            index += 1;
            processed += 1;
            continue;
        }
        const next = itemAt(contour, (index + 1) % contour.length);
        const end = next.onCurve ? next : midpoint(point, next);
        appendQuadratic(commands, current, point, end);
        current = end;
        index += next.onCurve ? 2 : 1;
        processed += next.onCurve ? 2 : 1;
    }
    commands.push({ type: 'closePath' });
    return commands;
}
export function pdfTrueTypeContoursToPath(contours: PdfGlyphContours): PdfTrueTypePathCommand[] {
    return contours.flatMap(contourToPath);
}
function transformContours(contours: PdfGlyphContours, matrix: [number, number, number, number, number, number]): PdfGlyphContours {
    const [a, b, c, d, e, f] = matrix;
    return contours.map((contour) => contour.map((point) => ({
        x: (a * point.x) + (c * point.y) + e,
        y: (b * point.x) + (d * point.y) + f,
        onCurve: point.onCurve,
    })));
}
function parseSimpleGlyph(data: Buffer, offset: number, contourCount: number): PdfGlyphContours | null {
    const endPoints: number[] = [];
    let cursor = offset + 10;
    for (let index = 0; index < contourCount; index += 1) {
        const endPoint = readPdfUInt16(data, cursor);
        if (typeof endPoint !== 'number')
            return null;
        endPoints.push(endPoint);
        cursor += 2;
    }
    const pointCount = (endPoints[endPoints.length - 1] ?? -1) + 1;
    const instructionLength = readPdfUInt16(data, cursor);
    if (typeof instructionLength !== 'number')
        return null;
    cursor += 2 + instructionLength;
    const flags: number[] = [];
    while (flags.length < pointCount && cursor < data.length) {
        const flag = data[cursor] ?? 0;
        cursor += 1;
        flags.push(flag);
        if ((flag & 0x08) !== 0) {
            const repeat = data[cursor] ?? 0;
            cursor += 1;
            for (let repeatIndex = 0; repeatIndex < repeat; repeatIndex += 1) {
                flags.push(flag);
            }
        }
    }
    if (flags.length !== pointCount) {
        return null;
    }
    const xs: number[] = [];
    let x = 0;
    for (const flag of flags) {
        if ((flag & 0x02) !== 0) {
            const delta = data[cursor] ?? 0;
            cursor += 1;
            x += (flag & 0x10) !== 0 ? delta : -delta;
        }
        else if ((flag & 0x10) === 0) {
            const delta = readPdfInt16(data, cursor);
            if (typeof delta !== 'number')
                return null;
            cursor += 2;
            x += delta;
        }
        xs.push(x);
    }
    const ys: number[] = [];
    let y = 0;
    for (const flag of flags) {
        if ((flag & 0x04) !== 0) {
            const delta = data[cursor] ?? 0;
            cursor += 1;
            y += (flag & 0x20) !== 0 ? delta : -delta;
        }
        else if ((flag & 0x20) === 0) {
            const delta = readPdfInt16(data, cursor);
            if (typeof delta !== 'number')
                return null;
            cursor += 2;
            y += delta;
        }
        ys.push(y);
    }
    const points = flags.map((flag, index) => ({
        x: xs[index] ?? 0,
        y: ys[index] ?? 0,
        onCurve: (flag & 0x01) !== 0,
    }));
    let start = 0;
    return endPoints.map((end) => {
        const contour = points.slice(start, end + 1);
        start = end + 1;
        return contour;
    });
}
function parseCompositeGlyph(data: Buffer, offset: number, readGlyphContours: (glyphIndex: number, depth: number) => PdfGlyphContours | null, depth: number): PdfGlyphContours | null {
    let cursor = offset + 10;
    let contours: PdfGlyphContours = [];
    let flags = MORE_COMPONENTS;
    while ((flags & MORE_COMPONENTS) !== 0) {
        const componentFlags = readPdfUInt16(data, cursor);
        const glyphIndex = readPdfUInt16(data, cursor + 2);
        if (typeof componentFlags !== 'number' || typeof glyphIndex !== 'number') {
            return null;
        }
        flags = componentFlags;
        cursor += 4;
        let arg1 = 0;
        let arg2 = 0;
        if ((flags & ARG_1_AND_2_ARE_WORDS) !== 0) {
            const first = readPdfInt16(data, cursor);
            const second = readPdfInt16(data, cursor + 2);
            if (typeof first !== 'number' || typeof second !== 'number')
                return null;
            arg1 = first;
            arg2 = second;
            cursor += 4;
        }
        else {
            arg1 = data.readInt8(cursor);
            arg2 = data.readInt8(cursor + 1);
            cursor += 2;
        }
        if ((flags & ARGS_ARE_XY_VALUES) === 0) {
            return null;
        }
        let matrix: [number, number, number, number, number, number] = [1, 0, 0, 1, arg1, arg2];
        if ((flags & WE_HAVE_A_SCALE) !== 0) {
            const scale = readPdfFixed2Dot14(data, cursor);
            if (typeof scale !== 'number')
                return null;
            cursor += 2;
            matrix = [scale, 0, 0, scale, arg1, arg2];
        }
        else if ((flags & WE_HAVE_AN_X_AND_Y_SCALE) !== 0) {
            const xScale = readPdfFixed2Dot14(data, cursor);
            const yScale = readPdfFixed2Dot14(data, cursor + 2);
            if (typeof xScale !== 'number' || typeof yScale !== 'number')
                return null;
            cursor += 4;
            matrix = [xScale, 0, 0, yScale, arg1, arg2];
        }
        else if ((flags & WE_HAVE_A_TWO_BY_TWO) !== 0) {
            const a = readPdfFixed2Dot14(data, cursor);
            const b = readPdfFixed2Dot14(data, cursor + 2);
            const c = readPdfFixed2Dot14(data, cursor + 4);
            const d = readPdfFixed2Dot14(data, cursor + 6);
            if (typeof a !== 'number' || typeof b !== 'number' || typeof c !== 'number' || typeof d !== 'number')
                return null;
            cursor += 8;
            matrix = [a, b, c, d, arg1, arg2];
        }
        const component = readGlyphContours(glyphIndex, depth + 1);
        if (component) {
            contours = contours.concat(transformContours(component, matrix));
        }
    }
    if ((flags & WE_HAVE_INSTRUCTIONS) !== 0) {
        const instructionLength = readPdfUInt16(data, cursor);
        if (typeof instructionLength !== 'number')
            return null;
    }
    return contours;
}
export function parsePdfTrueTypeGlyphContours(glyf: Buffer, glyphOffsets: number[], glyphCount: number, glyphIndex: number, depth: number, contourCache: Map<number, PdfGlyphContours | null>): PdfGlyphContours | null {
    if (depth > 8 || glyphIndex < 0 || glyphIndex >= glyphCount) {
        return null;
    }
    if (contourCache.has(glyphIndex)) {
        return contourCache.get(glyphIndex) ?? null;
    }
    const start = glyphOffsets[glyphIndex];
    const end = glyphOffsets[glyphIndex + 1];
    if (typeof start !== 'number' || typeof end !== 'number' || end <= start) {
        contourCache.set(glyphIndex, []);
        return [];
    }
    if (start < 0 || end > glyf.length) {
        contourCache.set(glyphIndex, null);
        return null;
    }
    const contourCount = readPdfInt16(glyf, start);
    if (typeof contourCount !== 'number') {
        contourCache.set(glyphIndex, null);
        return null;
    }
    const contours = contourCount >= 0
        ? parseSimpleGlyph(glyf, start, contourCount)
        : parseCompositeGlyph(glyf, start, (componentGlyphIndex, componentDepth) => parsePdfTrueTypeGlyphContours(glyf, glyphOffsets, glyphCount, componentGlyphIndex, componentDepth, contourCache), depth);
    contourCache.set(glyphIndex, contours);
    return contours;
}
