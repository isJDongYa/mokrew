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
import type { PdfMeshReadContext, PdfMeshTriangleSnapshot, PdfMeshVertex, PdfShadingSnapshot } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDictValue, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { createPdfMeshBitReader, createPdfMeshReadContext, pdfMeshTriangleSnapshot, pdfMeshVertexBitCount, readPdfMeshVertex, validPdfMeshBits, } from './pdfMeshShadingReader.js';
import { resolvePdfPatchMeshShading } from './pdfPatchMeshShadings.js';
function readType4MeshTriangles(input: {
  stream: PdfStreamValue;
  bitsPerFlag: number;
  readContext: PdfMeshReadContext; reader: ReturnType<typeof createPdfMeshBitReader> }): PdfMeshTriangleSnapshot[] | null {
    const reader = input.reader;
    const triangles: PdfMeshTriangleSnapshot[] = [];
    let previousTriangle: [PdfMeshVertex, PdfMeshVertex, PdfMeshVertex] | null = null;
    while (reader.canRead(input.bitsPerFlag + pdfMeshVertexBitCount(input.readContext))) {
        const flag = reader.readBits(input.bitsPerFlag);
        const vertex = readPdfMeshVertex(reader, input.readContext, true);
        if (flag === null || !vertex || flag > 2) {
            return null;
        }
        let triangle: [PdfMeshVertex, PdfMeshVertex, PdfMeshVertex] | null = null;
        if (flag === 0) {
            const secondFlag = reader.readBits(input.bitsPerFlag);
            const second = readPdfMeshVertex(reader, input.readContext, true);
            const thirdFlag = reader.readBits(input.bitsPerFlag);
            const third = readPdfMeshVertex(reader, input.readContext, true);
            if (secondFlag === null || thirdFlag === null || !second || !third) {
                return null;
            }
            triangle = [vertex, second, third];
        }
        else if (previousTriangle && flag === 1) {
            triangle = [previousTriangle[1], previousTriangle[2], vertex];
        }
        else if (previousTriangle && flag === 2) {
            triangle = [previousTriangle[0], previousTriangle[2], vertex];
        }
        else {
            return null;
        }
        triangles.push(pdfMeshTriangleSnapshot(triangle));
        previousTriangle = triangle;
    }
    return triangles.length > 0 ? triangles : null;
}
function readType5MeshTriangles(input: {
  stream: PdfStreamValue;
  verticesPerRow: number;
  readContext: PdfMeshReadContext; reader: ReturnType<typeof createPdfMeshBitReader> }): PdfMeshTriangleSnapshot[] | null {
    const reader = input.reader;
    const vertices: PdfMeshVertex[] = [];
    const bitsPerVertex = pdfMeshVertexBitCount(input.readContext);
    while (reader.canRead(bitsPerVertex)) {
        const vertex = readPdfMeshVertex(reader, input.readContext, true);
        if (!vertex) {
            return null;
        }
        vertices.push(vertex);
    }
    if (vertices.length < input.verticesPerRow * 2 || vertices.length % input.verticesPerRow !== 0) {
        return null;
    }
    const triangles: PdfMeshTriangleSnapshot[] = [];
    const rows = vertices.length / input.verticesPerRow;
    for (let row = 0; row < rows - 1; row += 1) {
        for (let column = 0; column < input.verticesPerRow - 1; column += 1) {
            const current = row * input.verticesPerRow + column;
            const nextRow = current + input.verticesPerRow;
            triangles.push(pdfMeshTriangleSnapshot([itemAt(vertices, current), itemAt(vertices, current + 1), itemAt(vertices, nextRow)]), pdfMeshTriangleSnapshot([itemAt(vertices, nextRow + 1), itemAt(vertices, current + 1), itemAt(vertices, nextRow)]));
        }
    }
    return triangles.length > 0 ? triangles : null;
}
export function resolvePdfMeshShading(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined, resources: PdfDictValue | null, environmentBonds: PdfEnvironment | undefined, renderingIntent: string | undefined): PdfShadingSnapshot | null {
    const stream = pdfStreamFromValue(resolvePdfValue(objects, value));
    if (!stream) {
        return null;
    }
    const shadingType = pdfNumericValue(pdfDictValue(objects, stream.dict, 'ShadingType'));
    if (shadingType === 6 || shadingType === 7) {
        return resolvePdfPatchMeshShading(objects, stream, shadingType, resources, environmentBonds, renderingIntent);
    }
    if (shadingType !== 4 && shadingType !== 5) {
        return null;
    }
    const readContext = createPdfMeshReadContext(objects, stream, resources, environmentBonds, renderingIntent);
    if (!readContext) {
        return null;
    }
    if (shadingType === 4) {
        const bitsPerFlag = validPdfMeshBits(pdfNumericValue(pdfDictValue(objects, stream.dict, 'BitsPerFlag')), true);
        if (bitsPerFlag === null) {
            return null;
        }
        const triangles = readType4MeshTriangles({stream,
            reader:createPdfMeshBitReader(objects,stream),
            bitsPerFlag,
            readContext,
        });
        return triangles ? { kind: 'mesh', meshType: 'free-form-gouraud-triangle', triangles } : null;
    }
    const rawVerticesPerRow = pdfNumericValue(pdfDictValue(objects, stream.dict, 'VerticesPerRow'));
    if (!Number.isInteger(rawVerticesPerRow) || rawVerticesPerRow === null || rawVerticesPerRow < 2) {
        return null;
    }
    const triangles = readType5MeshTriangles({stream,
        reader:createPdfMeshBitReader(objects,stream),
        verticesPerRow: rawVerticesPerRow,
        readContext,
    });
    return triangles ? { kind: 'mesh', meshType: 'lattice-gouraud-triangle', triangles } : null;
}
