import { optionalField } from '@mokrew/contracts/field-values';
import type { JpxTile, PdfJpxImageData } from '../pdfTypes.js';
import { JpxImage } from 'jpeg2000';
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
function jpxSampleCount(stream: Buffer) {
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
    return width * height * components;
}
function validateJpxImage(image: JpxImage): { width: number; height: number; components: number; tiles: JpxTile[] } {
    const width = image.width;
    const height = image.height;
    const components = image.componentsCount;
    const tiles = image.tiles;
    if (!Number.isInteger(width)
        || !Number.isInteger(height)
        || !Number.isInteger(components)
        || width <= 0
        || height <= 0
        || components <= 0
        || tiles.length === 0) {
        throw new Error('Invalid JPXDecode image dimensions');
    }
    return { width, height, components, tiles };
}
export function decodePdfJpxImage(bytes: Buffer | Uint8Array, maxOutputBytes = 256 * 1024 * 1024): PdfJpxImageData {
    const data=Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength);
    const {stream,channelDefinition}=jpxContainer(data);
    if (jpxSampleCount(stream) > maxOutputBytes) throw new RangeError('PDF JPEG 2000 raster exceeds the resource budget');
    const componentCount = stream.readUInt16BE(40);
    const componentDepths = Array.from({ length: componentCount }, (_, index) => (stream.readUInt8(42 + index * 3) & 0x7f) + 1);
    let decoderInput = data;
    if (componentDepths.includes(1)) {
        // The decoder uses signed JS shifts to narrow to eight bits, which zeroes one-bit channels.
        // Read these channels at an eight-bit level shift and expand samples around the midpoint below.
        decoderInput = Buffer.from(stream);
        for (const [index, depth] of componentDepths.entries()) {
            if (depth === 1) decoderInput[42 + index * 3] = (stream.readUInt8(42 + index * 3) & 0x80) | 7;
        }
    }
    const image = new JpxImage();
    if (!('failOnCorruptedImage' in image)) throw new Error('The JPEG 2000 decoder does not expose its error policy');
    image.failOnCorruptedImage = true;
    image.parse(decoderInput);
    const { width, height, components, tiles } = validateJpxImage(image);
    const channels=channelDefinition ? [channelDefinition.alpha,...channelDefinition.colors] : [];
    const layout=channels.length===components && new Set(channels).size===components
        && channels.every(index=>index<components) ? channelDefinition:undefined;
    const first=tiles[0];
    const singleTile = first && tiles.length === 1 && first.left === 0 && first.top === 0
        && first.width === width && first.height === height;
    const output = singleTile ? Buffer.from(first.items) : Buffer.alloc(width * height * components);
    if (!singleTile) {
        for (const tile of tiles) {
            const tileRowSize = tile.width * components;
            for (let row = 0; row < tile.height; row += 1) {
                const sourceStart = row * tileRowSize;
                const sourceEnd = sourceStart + tileRowSize;
                const targetStart = ((tile.top + row) * width + tile.left) * components;
                output.set(tile.items.subarray(sourceStart, sourceEnd), targetStart);
            }
        }
    }
    for (const [index, depth] of componentDepths.entries()) {
        if (depth !== 1) continue;
        for (let sample = index; sample < output.length; sample += components) {
            output[sample] = output.readUInt8(sample) >= 128 ? 255 : 0;
        }
    }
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
