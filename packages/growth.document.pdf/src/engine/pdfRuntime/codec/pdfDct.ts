import UTIF from 'utif';
const JPEG_FRAMES = new Set([0xc0,0xc1,0xc2,0xc3,0xc5,0xc6,0xc7,0xc9,0xca,0xcb,0xcd,0xce,0xcf]);
function jpegFrame(bytes: Buffer | Uint8Array) {
    const data = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (data[0] !== 0xff || data[1] !== 0xd8) throw new Error('Invalid JPEG start marker');
    let cursor = 2;
    let frame: { samples: number; components: number } | undefined;
    let adobeMarker = false;
    while (cursor < data.length) {
        if (data[cursor] !== 0xff) throw new Error('Invalid JPEG marker');
        while (data[cursor] === 0xff) cursor += 1;
        const marker = data[cursor++];
        if (marker===undefined) break;
        if (marker === 0x01 || marker >= 0xd0 && marker <= 0xd7) continue;
        if (marker === 0xd9 || cursor + 2 > data.length) break;
        const length = data.readUInt16BE(cursor);
        if (length < 2 || cursor + length > data.length) throw new Error('Truncated JPEG segment');
        if (marker === 0xee && length >= 14 && data.toString('ascii', cursor + 2, cursor + 7) === 'Adobe') {
            adobeMarker = true;
        }
        if (JPEG_FRAMES.has(marker)) {
            if (length < 8) throw new Error('Invalid JPEG frame segment');
            const rows = data.readUInt16BE(cursor + 3);
            const columns = data.readUInt16BE(cursor + 5);
            const components = data[cursor + 7];
            if (!rows || !columns || !components || length !== 8 + components * 3) throw new Error('Invalid JPEG frame dimensions');
            frame = { samples: rows * columns * components, components };
        }
        if (marker === 0xda) {
            if (!frame || data.lastIndexOf(Buffer.from([0xff,0xd9])) < cursor + length) break;
            return { ...frame, adobeMarker };
        }
        cursor += length;
    }
    throw new Error('JPEG image is missing its frame, scan, or end marker');
}
export function decodePdfDctData(data: Buffer, maxOutputBytes = 256 * 1024 * 1024, colorTransform: number | null): Buffer {
    const { samples, components, adobeMarker } = jpegFrame(data);
    if (samples > maxOutputBytes) throw new RangeError('PDF JPEG raster exceeds the resource budget');
    const decoder = new UTIF.JpegDecoder();
    const defaultTransform = components === 3 ? 1 : 0;
    if (!adobeMarker && (colorTransform === 0 || colorTransform === 1) && colorTransform !== defaultTransform && [3, 4].includes(components)) {
        // Supply the authored transform to the JPEG decoder without changing the stored PDF stream.
        const app14 = Buffer.from('ffee000e41646f626500640000000000', 'hex');
        app14[15] = colorTransform === 0 ? 0 : 2;
        decoder.parse(Buffer.concat([data.subarray(0, 2), app14, data.subarray(2)]));
    } else decoder.parse(data);
    return Buffer.from(decoder.getData(decoder.width, decoder.height));
}
