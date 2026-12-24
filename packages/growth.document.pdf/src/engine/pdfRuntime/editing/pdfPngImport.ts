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
import * as zlib from 'node:zlib';
import { pdfStreamOutputLimit } from '@mokrew/document/pdf/filters/pdfStreamLimits';
import { pdfCrc32 } from '../image/pdfCrc32.js';

const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const MAX_PNG_PIXELS = 100_000_000;
const MAX_PNG_DECODED_BYTES = 256 * 1024 * 1024;
const SUPPORTED_COLOR_CHANNELS = new Map([[0, 1], [2, 3], [3, 1], [4, 2], [6, 4]]);

// A large solid page can compress beyond the permitted expansion ratio.
// Choose an encoding the normal reader can decode without raising its limits.
export function compressPdfImageSamples(samples:Uint8Array) {
    const compressed=zlib.deflateSync(samples);
    if(samples.byteLength<=pdfStreamOutputLimit(compressed.length).maximum)return compressed;
    const fast=zlib.deflateSync(samples,{level:zlib.constants.Z_BEST_SPEED});
    if(samples.byteLength>pdfStreamOutputLimit(fast.length).maximum)
        throw new RangeError('PDF image exceeds the maximum decoded stream size');
    return fast;
}

export function decodePdfImportedPng(data: Buffer) {
    if (data.byteLength < PNG_SIGNATURE.byteLength || !data.subarray(0, PNG_SIGNATURE.byteLength).equals(PNG_SIGNATURE)) {
        throw new TypeError('PDF imported PNG has an invalid signature');
    }
    const chunks = readPngChunks(data);
    const ihdr = chunks.find(({ type }) => type === 'IHDR')?.data;
    if (!ihdr || ihdr.byteLength !== 13 || chunks[0]?.type !== 'IHDR') {
        throw new TypeError('PDF imported PNG must begin with one 13-byte IHDR chunk');
    }
    if (chunks.filter(({ type }) => type === 'IHDR').length !== 1
        || chunks.filter(({ type }) => type === 'IEND').length !== 1
        || chunks.at(-1)?.type !== 'IEND') {
        throw new TypeError('PDF imported PNG must contain exactly one IHDR and terminal IEND chunk');
    }
    const width = ihdr.readUInt32BE(0);
    const height = ihdr.readUInt32BE(4);
    const bitDepth = ihdr[8];
    const colorType = itemAt(ihdr, 9);
    const channels = SUPPORTED_COLOR_CHANNELS.get(colorType);
    if (width < 1 || height < 1 || width * height > MAX_PNG_PIXELS) {
        throw new RangeError(`PDF imported PNG must be at most ${MAX_PNG_PIXELS} pixels`);
    }
    if (bitDepth !== 8 || channels === undefined || ihdr[10] !== 0 || ihdr[11] !== 0 || ihdr[12] !== 0) {
        throw new TypeError('PDF imported PNG must be a non-interlaced 8-bit Gray, RGB, Indexed, GrayAlpha, or RGBA image');
    }
    const compressed = Buffer.concat(chunks.filter(({ type }) => type === 'IDAT').map(({ data: bytes }) => bytes));
    if (compressed.byteLength === 0) throw new TypeError('PDF imported PNG does not contain IDAT image data');
    const rowLength = width * channels;
    const expectedLength = (rowLength + 1) * height;
    if (!Number.isSafeInteger(expectedLength) || expectedLength > MAX_PNG_DECODED_BYTES) {
        throw new RangeError(`PDF imported PNG decoded bytes must be at most ${MAX_PNG_DECODED_BYTES}`);
    }
    let filtered: Buffer;
    try {
        filtered = zlib.inflateSync(compressed, { maxOutputLength: expectedLength });
    }
    catch (reason) {
        throw new TypeError(`PDF imported PNG IDAT could not be inflated: ${reason instanceof Error ? reason.message : String(reason)}`);
    }
    if (filtered.byteLength !== expectedLength) {
        throw new TypeError('PDF imported PNG decoded row length does not match IHDR geometry');
    }
    const samples = unfilterPngRows(filtered, width, height, channels);
    const palette = pngPalette(chunks, colorType);
    const transparency = chunks.find(({ type }) => type === 'tRNS')?.data;
    const separated = separatePngSamples(samples, width, height, colorType, palette, transparency);
    return Object.freeze({
        width,
        height,
        colorSpace: separated.colorSpace,
        samples: compressPdfImageSamples(separated.samples),
        alpha: separated.alpha?.some(value=>value!==255) ? compressPdfImageSamples(separated.alpha) : undefined,
    });
}

function readPngChunks(data: Buffer) {
    const chunks: { type: string; data: Buffer; }[] = [];
    let offset = PNG_SIGNATURE.byteLength;
    let ended = false;
    while (offset < data.byteLength) {
        if (ended || offset + 12 > data.byteLength) throw new TypeError('PDF imported PNG has a truncated or trailing chunk');
        const length = data.readUInt32BE(offset);
        const end = offset + 12 + length;
        if (end > data.byteLength) throw new TypeError('PDF imported PNG chunk length exceeds the file boundary');
        const typeBytes = data.subarray(offset + 4, offset + 8);
        const type = typeBytes.toString('ascii');
        if (!/^[A-Za-z]{4}$/u.test(type)) throw new TypeError('PDF imported PNG has an invalid chunk type');
        const chunkData = data.subarray(offset + 8, offset + 8 + length);
        if (pdfCrc32([typeBytes, chunkData]) !== data.readUInt32BE(offset + 8 + length)) {
            throw new TypeError(`PDF imported PNG ${type} chunk has an invalid CRC`);
        }
        if (!['IHDR', 'PLTE', 'IDAT', 'IEND', 'tRNS'].includes(type) && (itemAt(typeBytes, 0) & 0x20) === 0) {
            throw new TypeError(`PDF imported PNG uses unsupported critical chunk ${type}`);
        }
        chunks.push({ type, data: chunkData });
        ended = type === 'IEND';
        offset = end;
    }
    return chunks;
}

function unfilterPngRows(filtered: Buffer, width: number, height: number, channels: number) {
    const rowLength = width * channels;
    const output = Buffer.allocUnsafe(rowLength * height);
    for (let row = 0; row < height; row += 1) {
        const sourceOffset = row * (rowLength + 1);
        const targetOffset = row * rowLength;
        const filter = filtered[sourceOffset];
        if (filter === undefined || filter > 4) throw new TypeError(`PDF imported PNG uses invalid row filter ${filter}`);
        for (let column = 0; column < rowLength; column += 1) {
            const raw = filtered[sourceOffset + 1 + column];
            if (raw === undefined) throw new TypeError('Truncated PDF imported PNG row');
            const left = column >= channels ? output[targetOffset + column - channels] ?? 0 : 0;
            const above = row > 0 ? output[targetOffset - rowLength + column] ?? 0 : 0;
            const upperLeft = row > 0 && column >= channels ? output[targetOffset - rowLength + column - channels] ?? 0 : 0;
            const predictor = filter === 1 ? left
                : filter === 2 ? above
                    : filter === 3 ? Math.floor((left + above) / 2)
                        : filter === 4 ? paethPredictor(left, above, upperLeft) : 0;
            output[targetOffset + column] = (raw + predictor) & 0xff;
        }
    }
    return output;
}

function separatePngSamples(source: Buffer<ArrayBuffer>, width: number, height: number, colorType: number, palette: Buffer | undefined, transparency: Buffer | undefined) {
    const pixels = width * height;
    if (colorType === 0) {
        const transparent = transparencyValue(transparency, 2, 'grayscale');
        return { colorSpace: 'DeviceGray', samples: source, alpha: transparent === undefined ? undefined : alphaByGray(source, transparent) };
    }
    if (colorType === 2) {
        const transparent = transparencyRgb(transparency);
        return { colorSpace: 'DeviceRGB', samples: source, alpha: transparent ? alphaByRgb(source, transparent) : undefined };
    }
    if (colorType === 3) {
        if (!palette) throw new TypeError('Missing PDF imported indexed PNG palette');
        return expandIndexedPng(source, pixels, palette, transparency);
    }
    const colorChannels = colorType === 4 ? 1 : 3;
    const samples = Buffer.allocUnsafe(pixels * colorChannels);
    const alpha = Buffer.allocUnsafe(pixels);
    for (let pixel = 0; pixel < pixels; pixel += 1) {
        const sourceOffset = pixel * (colorChannels + 1);
        source.copy(samples, pixel * colorChannels, sourceOffset, sourceOffset + colorChannels);
        alpha[pixel] = itemAt(source, sourceOffset + colorChannels);
    }
    return { colorSpace: colorChannels === 1 ? 'DeviceGray' : 'DeviceRGB', samples, alpha };
}

function pngPalette(chunks: { type: string; data: Buffer; }[], colorType: number) {
    const palette = chunks.find(({ type }) => type === 'PLTE')?.data;
    if (colorType !== 3) return palette;
    if (!palette || palette.byteLength === 0 || palette.byteLength > 768 || palette.byteLength % 3 !== 0) {
        throw new TypeError('PDF imported indexed PNG requires a valid PLTE chunk');
    }
    return palette;
}

function expandIndexedPng(indexes: Uint8Array, pixels: number, palette: Buffer, transparency: Uint8Array | undefined) {
    if (transparency && transparency.byteLength > palette.byteLength / 3) {
        throw new TypeError('PDF imported indexed PNG tRNS exceeds its palette');
    }
    const samples = Buffer.allocUnsafe(pixels * 3);
    const alpha = transparency ? Buffer.allocUnsafe(pixels) : undefined;
    for (let pixel = 0; pixel < pixels; pixel += 1) {
        const index = itemAt(indexes, pixel);
        if (index * 3 + 2 >= palette.byteLength) throw new RangeError('PDF imported indexed PNG references a missing palette entry');
        palette.copy(samples, pixel * 3, index * 3, index * 3 + 3);
        if (alpha && transparency) alpha[pixel] = transparency[index] ?? 255;
    }
    return { colorSpace: 'DeviceRGB', samples, alpha };
}

function transparencyValue(value: Buffer | undefined, length: number, label: string) {
    if (!value) return undefined;
    if (value.byteLength !== length) throw new TypeError(`PDF imported PNG ${label} tRNS has an invalid length`);
    const sample = value.readUInt16BE(0);
    if (sample > 255) throw new TypeError(`PDF imported PNG ${label} tRNS exceeds 8-bit sample range`);
    return sample;
}

function transparencyRgb(value: Buffer | undefined) {
    if (!value) return undefined;
    if (value.byteLength !== 6) throw new TypeError('PDF imported PNG RGB tRNS has an invalid length');
    const samples = [value.readUInt16BE(0), value.readUInt16BE(2), value.readUInt16BE(4)];
    if (samples.some((sample) => sample > 255)) throw new TypeError('PDF imported PNG RGB tRNS exceeds 8-bit sample range');
    return samples;
}

function alphaByGray(samples: Uint8Array, transparent: number) {
    const alpha = Buffer.allocUnsafe(samples.byteLength);
    for (let index = 0; index < samples.byteLength; index += 1) {
        alpha[index] = samples[index] === transparent ? 0 : 255;
    }
    return alpha;
}

function alphaByRgb(samples: Uint8Array, transparent: number[]) {
    const alpha = Buffer.allocUnsafe(samples.byteLength / 3);
    for (let index = 0; index < alpha.byteLength; index += 1) {
        alpha[index] = samples[index * 3] === transparent[0]
            && samples[index * 3 + 1] === transparent[1]
            && samples[index * 3 + 2] === transparent[2] ? 0 : 255;
    }
    return alpha;
}

function paethPredictor(left: number, above: number, upperLeft: number) {
    const prediction = left + above - upperLeft;
    const leftDistance = Math.abs(prediction - left);
    const aboveDistance = Math.abs(prediction - above);
    const upperLeftDistance = Math.abs(prediction - upperLeft);
    return leftDistance <= aboveDistance && leftDistance <= upperLeftDistance
        ? left : aboveDistance <= upperLeftDistance ? above : upperLeft;
}
