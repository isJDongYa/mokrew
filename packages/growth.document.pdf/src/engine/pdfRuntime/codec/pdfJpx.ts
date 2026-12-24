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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfJpxImageData } from '../pdfTypes.js';
import { createPdfCodec } from './pdfCodecs.js';

function* jpxBoxes(data: Buffer) {
    for (let offset = 0; offset + 8 <= data.length;) {
        let length = data.readUInt32BE(offset);
        let headerLength = 8;
        if (length === 1) {
            if (offset + 16 > data.length) throw new Error('Truncated JPEG 2000 box');
            length = Number(data.readBigUInt64BE(offset + 8));
            headerLength = 16;
        }
        if (length === 0) length = data.length - offset;
        if (length < headerLength || length > data.length - offset) throw new Error('Invalid JPEG 2000 box length');
        yield {type:data.toString('ascii',offset + 4,offset + 8),data:data.subarray(offset + headerLength,offset + length)};
        offset += length;
    }
}
function imageChannelDefinition(data: Buffer) {
    const rows=data.length>=2 ? data.readUInt16BE(0) : 0;
    if (data.length!==2+rows*6 || rows>32) return undefined;
    const colors: { channel: number; association: number; }[]=[];
    let alpha: number | undefined;
    for (let offset=2;offset<data.length;offset+=6) {
        const channel=data.readUInt16BE(offset), type=data.readUInt16BE(offset+2), association=data.readUInt16BE(offset+4);
        if (type===0 && association>0 && association<65535) colors.push({channel,association});
        if (type===1 || type===2) {
            if (association!==0 || alpha!==undefined) return undefined;
            alpha=channel;
        }
    }
    return alpha===undefined ? undefined : {alpha,colors:colors.sort((a,b)=>a.association-b.association).map(row=>row.channel)};
}
function jpxContainer(data: Buffer) {
    if (data[0]===0xff && data[1]===0x4f) return {stream:data};
    let channelDefinition: ReturnType<typeof imageChannelDefinition>;
    for (const box of jpxBoxes(data)) {
        if (box.type==='jp2c') return {stream:box.data,channelDefinition};
        if (box.type!=='jp2h') continue;
        let mapped=false, channels: Buffer | undefined;
        for (const field of jpxBoxes(box.data)) {
            if (field.type==='cmap') { mapped=true; break; }
            if (field.type==='cdef') channels=field.data;
        }
        if (channels && !mapped) channelDefinition=imageChannelDefinition(channels);
    }
    throw new Error('JPEG 2000 image is missing its codestream');
}
function jpxGeometry(stream: Buffer) {
    if (stream.length < 42 || stream.readUInt32BE(0) !== 0xff4fff51 || stream.readUInt16BE(stream.length-2) !== 0xffd9) {
        throw new Error('JPEG 2000 image is missing its size or end marker');
    }
    const width = stream.readUInt32BE(8) - stream.readUInt32BE(16);
    const height = stream.readUInt32BE(12) - stream.readUInt32BE(20);
    const components = stream.readUInt16BE(40);
    const sizeLength = stream.readUInt16BE(4);
    if (width <= 0 || height <= 0 || components <= 0 || sizeLength !== 38 + components * 3 || 4 + sizeLength > stream.length) {
        throw new Error('Invalid JPEG 2000 image geometry');
    }
    return { width, height, components };
}

export function decodePdfJpxImage(bytes: Buffer | Uint8Array, maxOutputBytes = 256 * 1024 * 1024): PdfJpxImageData {
    const data=Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength);
    const {stream,channelDefinition}=jpxContainer(data);
    const { width, height, components } = jpxGeometry(stream);
    const samples = width * height * components;
    if (samples > maxOutputBytes) throw new RangeError('PDF JPEG 2000 raster exceeds the resource budget');
    const componentDepths = Array.from({ length: components }, (_, index) => (stream.readUInt8(42 + index * 3) & 0x7f) + 1);
    const codec = createPdfCodec(stream);
    const address = codec.jpx(samples);
    if (!address) throw new Error('Invalid JPEG 2000 image data');
    const output = Buffer.from(new Uint8Array(codec.memory.buffer, address, samples));
    const channels=channelDefinition ? [channelDefinition.alpha,...channelDefinition.colors] : [];
    const layout=channels.length===components && new Set(channels).size===components
        && channels.every(index=>index<components) ? channelDefinition:undefined;
    return {
        width,
        height,
        components,
        componentDepths,
        bitsPerComponent: 8,
        ...optionalField('channelDefinition', layout),
        data: output,
    };
}
export function decodePdfJpxData(data: Buffer, maxOutputBytes: number): Buffer {
    return decodePdfJpxImage(data, maxOutputBytes).data;
}
