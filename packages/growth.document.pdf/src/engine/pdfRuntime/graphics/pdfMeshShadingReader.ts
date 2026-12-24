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
import type { PdfEnvironment } from '../pdfTypes.js';
import type {
  PdfPaintingColorSpace, PdfMeshColor, PdfMeshPoint, PdfMeshReadContext, PdfMeshTriangleSnapshot,
  PdfMeshVertex,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { colorFromPdfPaintingSpace } from '../color/pdfColorspaces.js';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfDictValue, pdfNumberArray, pdfNumericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { createPdfShadingColorContext, resolvePdfShadingColorSpace, } from './pdfShadingColors.js';
export class PdfMeshBitReader {
    data;
    byteOffset = 0;
    bitOffset = 0;
    constructor(data: Buffer) {
        this.data = data;
    }
    canRead(bitCount: number) {
        return (this.data.length * 8) - ((this.byteOffset * 8) + this.bitOffset) >= bitCount;
    }
    readBits(bitCount: number) {
        if (bitCount <= 0 || bitCount > 32 || !this.canRead(bitCount)) {
            return null;
        }
        let value = 0;
        for (let index = 0; index < bitCount; index += 1) {
            const byte = this.data[this.byteOffset] ?? 0;
            value = (value * 2) + ((byte >> (7 - this.bitOffset)) & 1);
            this.bitOffset += 1;
            if (this.bitOffset === 8) {
                this.byteOffset += 1;
                this.bitOffset = 0;
            }
        }
        return value;
    }
    alignByte() {
        if (this.bitOffset > 0) {
            this.byteOffset += 1;
            this.bitOffset = 0;
        }
    }
}
function meshComponentCount(colorSpace: PdfPaintingColorSpace, hasFunction: boolean): number {
    return hasFunction ? 1 : pdfColorComponentCount(colorSpace);
}
export function validPdfMeshBits(value: number | null, allowFlagBits = false): number | null {
    const maximum = allowFlagBits ? 8 : 32;
    return value !== null && Number.isInteger(value) && value > 0 && value <= maximum ? value : null;
}
function decodeMeshSample(value: number, bits: number, start: number, end: number): number {
    return start + (value / ((2 ** bits) - 1)) * (end - start);
}
export function createPdfMeshBitReader(objects: Map<string, PdfIndirectObject>,stream: PdfStreamValue): PdfMeshBitReader {
    return new PdfMeshBitReader(decodePdfEmbeddedStreamData(objects,stream));
}
export function createPdfMeshReadContext(objects: Map<string, PdfIndirectObject>, stream: PdfStreamValue, resources: PdfDictValue | null, environmentBonds: PdfEnvironment | undefined, renderingIntent: string | undefined): PdfMeshReadContext | null {
    const colorSpaceValue = pdfDictValue(objects, stream.dict, 'ColorSpace') ?? pdfDictValue(objects, stream.dict, 'CS');
    const colorSpace = resolvePdfShadingColorSpace(objects, colorSpaceValue, resources, environmentBonds, renderingIntent);
    const bitsPerCoordinate = validPdfMeshBits(pdfNumericValue(pdfDictValue(objects, stream.dict, 'BitsPerCoordinate')));
    const bitsPerComponent = validPdfMeshBits(pdfNumericValue(pdfDictValue(objects, stream.dict, 'BitsPerComponent')));
    if (!colorSpace || bitsPerCoordinate === null || bitsPerComponent === null) {
        return null;
    }
    const functionValue = pdfDictValue(objects, stream.dict, 'Function');
    const componentCount = meshComponentCount(colorSpace, typeof functionValue !== 'undefined');
    const decode = pdfNumberArray(pdfDictValue(objects, stream.dict, 'Decode'));
    if (!decode || decode.length < 4 + componentCount * 2) {
        return null;
    }
    return {
        bitsPerCoordinate,
        bitsPerComponent,
        componentCount,
        decode,
        colorSpace,
        colorContext: createPdfShadingColorContext(objects, environmentBonds, renderingIntent),
        functionValue,
    };
}
export function pdfMeshPointBitCount(context: PdfMeshReadContext): number {
    return 2 * context.bitsPerCoordinate;
}
export function pdfMeshColorBitCount(context: PdfMeshReadContext): number {
    return context.componentCount * context.bitsPerComponent;
}
export function pdfMeshVertexBitCount(context: PdfMeshReadContext): number {
    return pdfMeshPointBitCount(context) + pdfMeshColorBitCount(context);
}
export function readPdfMeshPoint(reader: PdfMeshBitReader, context: PdfMeshReadContext): PdfMeshPoint | null {
    const x = reader.readBits(context.bitsPerCoordinate);
    const y = reader.readBits(context.bitsPerCoordinate);
    if (x === null || y === null) {
        return null;
    }
    return [
        decodeMeshSample(x, context.bitsPerCoordinate, context.decode[0] ?? 0, context.decode[1] ?? 1),
        decodeMeshSample(y, context.bitsPerCoordinate, context.decode[2] ?? 0, context.decode[3] ?? 1),
    ];
}
export function readPdfMeshColor(reader: PdfMeshBitReader, context: PdfMeshReadContext): PdfMeshColor | null {
    const components: number[] = [];
    for (let index = 0; index < context.componentCount; index += 1) {
        const raw = reader.readBits(context.bitsPerComponent);
        if (raw === null) {
            return null;
        }
        components.push(decodeMeshSample(raw, context.bitsPerComponent, context.decode[4 + index * 2] ?? 0, context.decode[5 + index * 2] ?? 1));
    }
    const colorComponents = typeof context.functionValue === 'undefined'
        ? components
        : context.colorContext.evaluateFunction(context.functionValue, components) ?? components;
    return colorFromPdfPaintingSpace(context.colorContext, context.colorSpace, colorComponents);
}
export function readPdfMeshVertex(reader: PdfMeshBitReader, context: PdfMeshReadContext, alignByte: boolean): PdfMeshVertex | null {
    const point = readPdfMeshPoint(reader, context);
    const color = readPdfMeshColor(reader, context);
    if (!point || !color) {
        return null;
    }
    if (alignByte) {
        reader.alignByte();
    }
    return { point, color };
}
export function pdfMeshTriangleSnapshot(vertices: [PdfMeshVertex, PdfMeshVertex, PdfMeshVertex]): PdfMeshTriangleSnapshot {
    return {
        points: [vertices[0].point, vertices[1].point, vertices[2].point],
        colors: [vertices[0].color, vertices[1].color, vertices[2].color],
    };
}
