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
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type SoundEncoding = 'Raw' | 'Signed' | 'muLaw' | 'ALaw';

interface SoundLayout {
    samplingRate: number;
    channels: number;
    bits: number;
    encoding: SoundEncoding;
    littleEndian?: boolean;
    frameCount?: number;
}

const audioLimit = 24 * 1024 * 1024;

function validLayout(samplingRate: unknown, channels: unknown, bits: unknown, encoding: unknown): SoundLayout | undefined {
    if (typeof samplingRate !== 'number' || !Number.isFinite(samplingRate) || samplingRate < 1 || samplingRate > 384_000
        || typeof channels !== 'number' || !Number.isInteger(channels) || channels < 1 || channels > 8
        || typeof bits !== 'number' || !Number.isInteger(bits) || bits < 1 || bits > 32
        || encoding !== 'Raw' && encoding !== 'Signed' && encoding !== 'muLaw' && encoding !== 'ALaw'
        || (encoding === 'muLaw' || encoding === 'ALaw') && bits !== 8) return undefined;
    return { samplingRate: Math.round(samplingRate), channels, bits, encoding: encoding };
}

function sampleOf(value: number, layout: SoundLayout) {
    if (layout.encoding === 'muLaw') {
        const code = value ^ 255;
        const magnitude = (((code & 15) << 3) + 132) << ((code >>> 4) & 7);
        return code & 128 ? 132 - magnitude : magnitude - 132;
    }
    if (layout.encoding === 'ALaw') {
        const code = value ^ 85;
        const encoded = (code & 15) << 4;
        const segment = (code >>> 4) & 7;
        const magnitude = segment === 0 ? encoded + 8 : (encoded + 264) << (segment - 1);
        return code & 128 ? magnitude : -magnitude;
    }
    const center = 2 ** (layout.bits - 1);
    const signed = layout.encoding === 'Raw' ? value - center : value >= center ? value - center * 2 : value;
    return Math.floor(signed * 32768 / center);
}

function packedWord(bytes: Buffer, start: number, bits: number) {
    let value = 0;
    while (bits > 0) {
        const shift = start % 8;
        const take = Math.min(8 - shift, bits);
        const byte = itemAt(bytes, Math.floor(start / 8));
        value = value * (2 ** take) + ((byte >> (8 - shift - take)) & ((1 << take) - 1));
        bits -= take;
        start += take;
    }
    return value;
}

function wavHeader(layout: SoundLayout, dataLength: number) {
    const header=Buffer.alloc(44);
    header.write('RIFF',0,'ascii');
    header.writeUInt32LE(36 + dataLength,4);
    header.write('WAVEfmt ',8,'ascii');
    header.writeUInt32LE(16,16);
    header.writeUInt16LE(1,20);
    header.writeUInt16LE(layout.channels,22);
    header.writeUInt32LE(layout.samplingRate,24);
    header.writeUInt32LE(layout.samplingRate * layout.channels * 2,28);
    header.writeUInt16LE(layout.channels * 2,32);
    header.writeUInt16LE(16,34);
    header.write('data',36,'ascii');
    header.writeUInt32LE(dataLength,40);
    return header;
}

function waveform(bytes: Buffer, layout: SoundLayout) {
    const { bits, channels } = layout;
    const available = Math.floor((bytes.length * 8) / (bits * channels));
    const frames = layout.frameCount ?? available;
    const sampleCount = frames * channels;
    if (!frames || frames > available || sampleCount * 2 + 44 > audioLimit) return undefined;
    const result = Buffer.allocUnsafe(44 + sampleCount * 2);
    wavHeader(layout, sampleCount * 2).copy(result);
    const bytesPerSample = bits / 8;
    for (let sample = 0; sample < sampleCount; sample++) {
        const value = Number.isInteger(bytesPerSample)
            ? layout.littleEndian ? bytes.readUIntLE(sample * bytesPerSample,bytesPerSample)
                : bytes.readUIntBE(sample * bytesPerSample,bytesPerSample)
            : packedWord(bytes,sample * bits,bits);
        result.writeInt16LE(sampleOf(value, layout),44 + sample * 2);
    }
    return result;
}

function readAiff(bytes: Buffer) {
    const end = bytes.readUInt32BE(4) + 8;
    if (end > bytes.length || end < 12) return undefined;
    const compressed = bytes.toString('ascii',8,12) === 'AIFC';
    const descriptors = new Map<string,Buffer>();
    for (let at=12; at + 8 <= end;) {
        const type = bytes.toString('ascii',at,at + 4);
        const length = bytes.readUInt32BE(at + 4);
        const next = at + 8 + length;
        if (next > end) return undefined;
        if (type === 'COMM' || type === 'SSND') {
            if (descriptors.has(type)) return undefined;
            descriptors.set(type,bytes.subarray(at + 8,next));
        }
        if (descriptors.size === 2) break;
        at = next + (length % 2);
    }
    const common = descriptors.get('COMM');
    const sound = descriptors.get('SSND');
    if (!common || common.length < (compressed ? 22 : 18) || !sound || sound.length < 8) return undefined;
    const rateExponent = common.readUInt16BE(8) - 16383;
    const rate = Number(common.readBigUInt64BE(10)) * 2 ** (rateExponent - 63);
    const format = compressed ? common.toString('ascii',18,22) : 'NONE';
    const encoding = ({NONE:'Signed',twos:'Signed',sowt:'Signed',ulaw:'muLaw',ULAW:'muLaw',alaw:'ALaw',ALAW:'ALaw'})[format];
    const bits = encoding === 'ALaw' || encoding === 'muLaw' ? 8 : common.readUInt16BE(6);
    const channels = common.readUInt16BE(0);
    const frames = common.readUInt32BE(2);
    const first = 8 + sound.readUInt32BE(0);
    const layout = validLayout(rate,channels,bits,encoding);
    if (!layout || first >= sound.length || !frames) return undefined;
    // AIFF rounds a non-byte-aligned sample up to the next byte with zero low bits.
    layout.bits = 8 * Math.ceil(layout.bits / 8);
    return waveform(sound.subarray(first),{ ...layout, littleEndian:format === 'sowt', frameCount:frames });
}

function readAu(bytes: Buffer) {
    const start = bytes.readUInt32BE(4);
    const length = bytes.readUInt32BE(8);
    const encoding = ({
        1:[8,'muLaw'], 2:[8,'Signed'], 3:[16,'Signed'], 4:[24,'Signed'], 5:[32,'Signed'], 27:[8,'ALaw'],
    } as const)[bytes.readUInt32BE(12)];
    const end = length === 0xffffffff ? bytes.length : start + length;
    if (!encoding || start < 24 || end > bytes.length || start >= end) return undefined;
    const layout = validLayout(bytes.readUInt32BE(16),bytes.readUInt32BE(20),encoding[0],encoding[1]);
    return layout ? waveform(bytes.subarray(start,end),layout) : undefined;
}

function selfDescribingWaveform(bytes: Buffer) {
    const type = bytes.toString('latin1',0,4);
    const subtype = bytes.toString('latin1',8,12);
    if (type === 'RIFF' && subtype === 'WAVE' && bytes.length >= 12 && bytes.readUInt32LE(4) + 8 <= bytes.length) return bytes;
    if (type === 'FORM' && ['AIFF','AIFC'].includes(subtype) && bytes.length >= 12) return readAiff(bytes);
    if (type === '.snd' && bytes.length >= 24) return readAu(bytes);
    return undefined;
}

function field(document: PdfDocumentModel, stream: {dict:{entries:Record<string, unknown>}}, key: string) {
    return document.resolve(stream.dict.entries[key]);
}

function inlineLayout(document: PdfDocumentModel, stream: {dict:{entries:Record<string, unknown>}}) {
    if (field(document,stream,'CO') != null || field(document,stream,'CP') != null) return undefined;
    return validLayout(field(document,stream,'R'),field(document,stream,'C') ?? 1,field(document,stream,'B') ?? 8,
        pdfNameValue(field(document,stream,'E')) ?? 'Raw');
}

export function inspectPdfLegacySound(document: PdfDocumentModel, value: unknown) {
    const stream=document.resolve(value);
    if (!isPdfStream(stream) || stream.data.length > audioLimit) return undefined;
    const file=field(document,stream,'F');
    if (file == null) return { embedded:true, playable:!!inlineLayout(document,stream) };
    const alternatives=isPdfDict(file) ? document.resolve(file.entries.EF) : undefined;
    const embedded=isPdfDict(alternatives) && ['UF','F','Unix','DOS','Mac'].some(key=>{
        const payload=document.resolve(alternatives.entries[key]);
        return isPdfStream(payload) && payload.data.length <= audioLimit && payload.dict.entries.F == null;
    });
    return {embedded,playable:embedded};
}

export function readPdfLegacySound(document: PdfDocumentModel, value: unknown) {
    const stream=document.resolve(value);
    if (!isPdfStream(stream) || !inspectPdfLegacySound(document,value)?.playable) return undefined;
    try {
        const decoded=decodePdfEmbeddedStreamData(document.objects,stream,{limits:{maxDecodedBytes:audioLimit}});
        const container=selfDescribingWaveform(decoded);
        // Some existing PDFs use a complete WAV as inline data. Preserve that behavior.
        if (container && container.length <= audioLimit) return container;
        if (field(document,stream,'F') != null || decoded.length > audioLimit) return undefined;
        const layout=inlineLayout(document,stream);
        return layout ? waveform(decoded,layout) : undefined;
    } catch {
        return undefined;
    }
}
