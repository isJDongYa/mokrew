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
import type { PdfPredictorDict } from '../pdfTypes.js';
function numericFilterValue(value: unknown): number | null {
    return typeof value === 'number' && Number.isFinite(value) ? value : null;
}
function applyTiffPredictor(data: Buffer, colors: number, bits: number, columns: number, rowLength: number) {
    if (![1,2,4,8,16].includes(bits) || data.length%rowLength!==0) throw new RangeError('Invalid PDF TIFF predictor layout');
    const output=Buffer.from(data);
    const mask=2**bits-1;
    const samples=columns*colors;
    const previous=new Uint16Array(colors);
    for (let row=0;row<output.length;row+=rowLength) {
        previous.fill(0);
        for (let sample=0;sample<samples;sample+=1) {
            const channel=sample%colors;
            const at=row+Math.floor(sample*bits/8);
            const previousSample = previous[channel] ?? 0;
            if (bits===16) {
                const value=(output.readUInt16BE(at)+previousSample)&mask;
                output.writeUInt16BE(value,at);
                previous[channel]=value;
            } else {
                const shift=8-bits-(sample*bits)%8;
                const value=((output.readUInt8(at)>>shift&mask)+previousSample)&mask;
                output[at]=(output.readUInt8(at)&~(mask<<shift))|(value<<shift);
                previous[channel]=value;
            }
        }
    }
    return output;
}
export function applyPdfPredictor(data: Buffer, params: PdfPredictorDict | null | undefined): Buffer {
    const predictor = numericFilterValue(params?.entries.Predictor) ?? 1;
    if (predictor === 1) {
        return data;
    }
    if (predictor !== 2 && ![10, 11, 12, 13, 14, 15].includes(predictor)) {
        throw new RangeError('Invalid PDF predictor code');
    }
    const colors = numericFilterValue(params?.entries.Colors) ?? 1;
    const bitsPerComponent = numericFilterValue(params?.entries.BitsPerComponent) ?? 8;
    const columns = numericFilterValue(params?.entries.Columns) ?? 1;
    const rowBits = colors * bitsPerComponent * columns;
    const emptyPng = data.length === 0 && predictor !== 2;
    if (![colors,bitsPerComponent,columns].every(value=>Number.isSafeInteger(value)&&value>0)
        || !Number.isSafeInteger(rowBits) || (!emptyPng && rowBits > data.length * 8 + 8)) {
        throw new RangeError('Invalid PDF predictor dimensions');
    }
    if (emptyPng) return data;
    const bytesPerPixel = Math.max(1, Math.ceil((colors * bitsPerComponent) / 8));
    const rowLength = Math.ceil(rowBits / 8);
    if (predictor === 2) {
        return applyTiffPredictor(data,colors,bitsPerComponent,columns,rowLength);
    }
    if (data.length % (rowLength + 1) !== 0) throw new RangeError('PDF PNG predictor row is truncated');
    const output = Buffer.alloc(data.length / (rowLength + 1) * rowLength);
    let inputOffset = 0;
    let outputOffset = 0;
    let previousRow = Buffer.alloc(rowLength);
    while (inputOffset < data.length && outputOffset < output.length) {
        const filterType = data[inputOffset] ?? 0;
        if (filterType > 4) throw new RangeError('Invalid PDF PNG predictor row filter');
        inputOffset += 1;
        const row = Buffer.from(data.subarray(inputOffset, inputOffset + rowLength));
        inputOffset += rowLength;
        for (let index = 0; index < rowLength; index += 1) {
            const left = index >= bytesPerPixel ? row[index - bytesPerPixel] ?? 0 : 0;
            const up = previousRow[index] ?? 0;
            const upLeft = index >= bytesPerPixel ? previousRow[index - bytesPerPixel] ?? 0 : 0;
            if (filterType === 1) {
                row[index] = ((row[index] ?? 0) + left) & 0xff;
            }
            else if (filterType === 2) {
                row[index] = ((row[index] ?? 0) + up) & 0xff;
            }
            else if (filterType === 3) {
                row[index] = ((row[index] ?? 0) + Math.floor((left + up) / 2)) & 0xff;
            }
            else if (filterType === 4) {
                const pa = Math.abs(up - upLeft);
                const pb = Math.abs(left - upLeft);
                const pc = Math.abs(left + up - 2 * upLeft);
                const predictorValue = pa <= pb && pa <= pc ? left : pb <= pc ? up : upLeft;
                row[index] = ((row[index] ?? 0) + predictorValue) & 0xff;
            }
        }
        row.copy(output, outputOffset);
        previousRow = row;
        outputOffset += rowLength;
    }
    return output;
}
