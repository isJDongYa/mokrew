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
import type { PdfEnvironment } from '../pdfTypes.js';
import type {
  PdfMeshColor, PdfMeshPoint, PdfMeshReadContext, PdfMeshTriangleSnapshot, PdfMeshVertex,
  PdfPatchMeshPatch, PdfPatchMeshType, PdfShadingSnapshot,
} from '../pdfTypes.js';
import type { PdfIndirectObject, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDictValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { createPdfMeshBitReader, createPdfMeshReadContext, pdfMeshColorBitCount, pdfMeshPointBitCount, pdfMeshTriangleSnapshot, readPdfMeshColor, readPdfMeshPoint, validPdfMeshBits, } from './pdfMeshShadingReader.js';
const PATCH_SUBDIVISIONS = 4;
function vectorAt(points: PdfMeshPoint[], index: number): PdfMeshPoint {
    return points[index] ?? [0, 0];
}
function combinePoint(terms: Array<[number, PdfMeshPoint]>): PdfMeshPoint {
    const [x, y] = terms.reduce((sum, [scale, point]) => [
        sum[0] + point[0] * scale,
        sum[1] + point[1] * scale,
    ], [0, 0]);
    return [x / 9, y / 9];
}
function completeCoonsPatch(points: PdfMeshPoint[]): PdfMeshPoint[] {
    const output = [...points];
    output[5] = combinePoint([
        [-4, vectorAt(output, 0)],
        [6, vectorAt(output, 1)],
        [6, vectorAt(output, 4)],
        [-2, vectorAt(output, 3)],
        [-2, vectorAt(output, 12)],
        [3, vectorAt(output, 13)],
        [3, vectorAt(output, 7)],
        [-1, vectorAt(output, 15)],
    ]);
    output[6] = combinePoint([
        [-4, vectorAt(output, 3)],
        [6, vectorAt(output, 2)],
        [6, vectorAt(output, 7)],
        [-2, vectorAt(output, 0)],
        [-2, vectorAt(output, 15)],
        [3, vectorAt(output, 14)],
        [3, vectorAt(output, 4)],
        [-1, vectorAt(output, 12)],
    ]);
    output[9] = combinePoint([
        [-4, vectorAt(output, 12)],
        [6, vectorAt(output, 13)],
        [6, vectorAt(output, 8)],
        [-2, vectorAt(output, 15)],
        [-2, vectorAt(output, 0)],
        [3, vectorAt(output, 1)],
        [3, vectorAt(output, 11)],
        [-1, vectorAt(output, 3)],
    ]);
    output[10] = combinePoint([
        [-4, vectorAt(output, 15)],
        [6, vectorAt(output, 14)],
        [6, vectorAt(output, 11)],
        [-2, vectorAt(output, 12)],
        [-2, vectorAt(output, 3)],
        [3, vectorAt(output, 2)],
        [3, vectorAt(output, 8)],
        [-1, vectorAt(output, 0)],
    ]);
    return output;
}
function patchPointsFromFlagZero(type: PdfPatchMeshType, rawPoints: PdfMeshPoint[]): PdfMeshPoint[] {
    const points: PdfMeshPoint[] = [];
    points[0] = rawPoints[0] ?? [0, 0];
    points[1] = rawPoints[1] ?? [0, 0];
    points[2] = rawPoints[2] ?? [0, 0];
    points[3] = rawPoints[3] ?? [0, 0];
    points[7] = rawPoints[4] ?? [0, 0];
    points[11] = rawPoints[5] ?? [0, 0];
    points[15] = rawPoints[6] ?? [0, 0];
    points[14] = rawPoints[7] ?? [0, 0];
    points[13] = rawPoints[8] ?? [0, 0];
    points[12] = rawPoints[9] ?? [0, 0];
    points[8] = rawPoints[10] ?? [0, 0];
    points[4] = rawPoints[11] ?? [0, 0];
    if (type === 7) {
        points[5] = rawPoints[12] ?? [0, 0];
        points[6] = rawPoints[13] ?? [0, 0];
        points[10] = rawPoints[14] ?? [0, 0];
        points[9] = rawPoints[15] ?? [0, 0];
        return points;
    }
    return completeCoonsPatch(points);
}
function connectedPatchPoints(type: PdfPatchMeshType, flag: number, previous: PdfPatchMeshPatch, rawPoints: PdfMeshPoint[]): PdfMeshPoint[] | null {
    const points: PdfMeshPoint[] = [];
    if (flag === 1) {
        points[0] = vectorAt(previous.points, 3);
        points[1] = vectorAt(previous.points, 7);
        points[2] = vectorAt(previous.points, 11);
        points[3] = vectorAt(previous.points, 15);
    }
    else if (flag === 2) {
        points[0] = vectorAt(previous.points, 15);
        points[1] = vectorAt(previous.points, 14);
        points[2] = vectorAt(previous.points, 13);
        points[3] = vectorAt(previous.points, 12);
    }
    else if (flag === 3) {
        points[0] = vectorAt(previous.points, 12);
        points[1] = vectorAt(previous.points, 8);
        points[2] = vectorAt(previous.points, 4);
        points[3] = vectorAt(previous.points, 0);
    }
    else {
        return null;
    }
    points[7] = rawPoints[0] ?? [0, 0];
    points[11] = rawPoints[1] ?? [0, 0];
    points[15] = rawPoints[2] ?? [0, 0];
    points[14] = rawPoints[3] ?? [0, 0];
    points[13] = rawPoints[4] ?? [0, 0];
    points[12] = rawPoints[5] ?? [0, 0];
    points[8] = rawPoints[6] ?? [0, 0];
    points[4] = rawPoints[7] ?? [0, 0];
    if (type === 7) {
        points[5] = rawPoints[8] ?? [0, 0];
        points[6] = rawPoints[9] ?? [0, 0];
        points[10] = rawPoints[10] ?? [0, 0];
        points[9] = rawPoints[11] ?? [0, 0];
        return points;
    }
    return completeCoonsPatch(points);
}
function connectedPatchColors(flag: number, previous: PdfPatchMeshPatch, rawColors: PdfMeshColor[]): [PdfMeshColor, PdfMeshColor, PdfMeshColor, PdfMeshColor] | null {
    const [first = [0, 0, 0], second = [0, 0, 0]] = rawColors;
    if (flag === 1) {
        return [previous.colors[1], previous.colors[2], first, second];
    }
    if (flag === 2) {
        return [previous.colors[2], previous.colors[3], first, second];
    }
    if (flag === 3) {
        return [previous.colors[3], previous.colors[0], first, second];
    }
    return null;
}
function readPatchPoints(reader: ReturnType<typeof createPdfMeshBitReader>, context: PdfMeshReadContext, count: number): PdfMeshPoint[] | null {
    const points: PdfMeshPoint[] = [];
    for (let index = 0; index < count; index += 1) {
        const point = readPdfMeshPoint(reader, context);
        if (!point) {
            return null;
        }
        points.push(point);
    }
    return points;
}
function readPatchColors(reader: ReturnType<typeof createPdfMeshBitReader>, context: PdfMeshReadContext, count: number): PdfMeshColor[] | null {
    const colors: PdfMeshColor[] = [];
    for (let index = 0; index < count; index += 1) {
        const color = readPdfMeshColor(reader, context);
        if (!color) {
            return null;
        }
        colors.push(color);
    }
    return colors;
}
function bezierBasis(value: number): [number, number, number, number] {
    const inverse = 1 - value;
    return [
        inverse ** 3,
        3 * value * (inverse ** 2),
        3 * (value ** 2) * inverse,
        value ** 3,
    ];
}
function patchPointAt(points: PdfMeshPoint[], u: number, v: number): PdfMeshPoint {
    const uBasis = bezierBasis(u);
    const vBasis = bezierBasis(v);
    let x = 0;
    let y = 0;
    for (let row = 0; row < 4; row += 1) {
        for (let column = 0; column < 4; column += 1) {
            const point = vectorAt(points, row * 4 + column);
            const factor = itemAt(vBasis, row) * itemAt(uBasis, column);
            x += point[0] * factor;
            y += point[1] * factor;
        }
    }
    return [x, y];
}
function patchColorAt(colors: [PdfMeshColor, PdfMeshColor, PdfMeshColor, PdfMeshColor], u: number, v: number): PdfMeshColor {
    const weights:[number,number,number,number] = [
        (1 - u) * (1 - v),
        u * (1 - v),
        u * v,
        (1 - u) * v,
    ];
    return [
        colors[0][0] * weights[0] + colors[1][0] * weights[1] + colors[2][0] * weights[2] + colors[3][0] * weights[3],
        colors[0][1] * weights[0] + colors[1][1] * weights[1] + colors[2][1] * weights[2] + colors[3][1] * weights[3],
        colors[0][2] * weights[0] + colors[1][2] * weights[1] + colors[2][2] * weights[2] + colors[3][2] * weights[3],
    ];
}
function triangulatePatch(patch: PdfPatchMeshPatch): PdfMeshTriangleSnapshot[] {
    const vertices: PdfMeshVertex[] = [];
    for (let row = 0; row <= PATCH_SUBDIVISIONS; row += 1) {
        for (let column = 0; column <= PATCH_SUBDIVISIONS; column += 1) {
            const u = column / PATCH_SUBDIVISIONS;
            const v = row / PATCH_SUBDIVISIONS;
            vertices.push({
                point: patchPointAt(patch.points, u, v),
                color: patchColorAt(patch.colors, u, v),
            });
        }
    }
    const triangles: PdfMeshTriangleSnapshot[] = [];
    const verticesPerRow = PATCH_SUBDIVISIONS + 1;
    for (let row = 0; row < PATCH_SUBDIVISIONS; row += 1) {
        for (let column = 0; column < PATCH_SUBDIVISIONS; column += 1) {
            const current = row * verticesPerRow + column;
            const right = current + 1;
            const nextRow = current + verticesPerRow;
            const nextRight = nextRow + 1;
            triangles.push(pdfMeshTriangleSnapshot([itemAt(vertices, current), itemAt(vertices, right), itemAt(vertices, nextRow)]), pdfMeshTriangleSnapshot([itemAt(vertices, nextRight), itemAt(vertices, right), itemAt(vertices, nextRow)]));
        }
    }
    return triangles;
}
function patchPayloadBitCount(type: PdfPatchMeshType, flag: number, context: PdfMeshReadContext): number {
    const pointCount = flag === 0 ? (type === 6 ? 12 : 16) : (type === 6 ? 8 : 12);
    const colorCount = flag === 0 ? 4 : 2;
    return pointCount * pdfMeshPointBitCount(context) + colorCount * pdfMeshColorBitCount(context);
}
function minimumPatchPayloadBitCount(type: PdfPatchMeshType, context: PdfMeshReadContext): number {
    return (type === 6 ? 8 : 12) * pdfMeshPointBitCount(context) + 2 * pdfMeshColorBitCount(context);
}
export function resolvePdfPatchMeshShading(objects: Map<string, PdfIndirectObject>, stream: PdfStreamValue, shadingType: PdfPatchMeshType, resources: import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue | null, environmentBonds: PdfEnvironment | undefined, renderingIntent: string | undefined): PdfShadingSnapshot | null {
    const bitsPerFlag = validPdfMeshBits(pdfNumericValue(pdfDictValue(objects, stream.dict, 'BitsPerFlag')), true);
    const readContext = createPdfMeshReadContext(objects, stream, resources, environmentBonds, renderingIntent);
    if (bitsPerFlag === null || !readContext) {
        return null;
    }
    const reader = createPdfMeshBitReader(objects,stream);
    const triangles: PdfMeshTriangleSnapshot[] = [];
    let previousPatch: PdfPatchMeshPatch | null = null;
    while (reader.canRead(bitsPerFlag + minimumPatchPayloadBitCount(shadingType, readContext))) {
        const flag = reader.readBits(bitsPerFlag);
        if (flag === null || flag > 3) {
            return null;
        }
        if (!reader.canRead(patchPayloadBitCount(shadingType, flag, readContext))) {
            return null;
        }
        const pointCount = flag === 0 ? (shadingType === 6 ? 12 : 16) : (shadingType === 6 ? 8 : 12);
        const colorCount = flag === 0 ? 4 : 2;
        const rawPoints = readPatchPoints(reader, readContext, pointCount);
        const rawColors = readPatchColors(reader, readContext, colorCount);
        if (!rawPoints || !rawColors) {
            return null;
        }
        const points: PdfMeshPoint[] | null = flag === 0
            ? patchPointsFromFlagZero(shadingType, rawPoints)
            : previousPatch ? connectedPatchPoints(shadingType, flag, previousPatch, rawPoints) : null;
        const colors: [PdfMeshColor, PdfMeshColor, PdfMeshColor, PdfMeshColor] | null = flag === 0
            ? [itemAt(rawColors, 0), itemAt(rawColors, 1), itemAt(rawColors, 2), itemAt(rawColors, 3)]
            : previousPatch ? connectedPatchColors(flag, previousPatch, rawColors) : null;
        if (!points || !colors) {
            return null;
        }
        previousPatch = { points, colors };
        triangles.push(...triangulatePatch(previousPatch));
    }
    if (triangles.length === 0) {
        return null;
    }
    return {
        kind: 'mesh',
        meshType: shadingType === 6 ? 'coons-patch' : 'tensor-product-patch',
        triangles,
    };
}
