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
import CFB from 'cfb';

// MS-OLEDS OLENativeStream, with the Package object's Unicode path extension.
const packageClassId = '0c00030000000000c000000000000046';
const oleMarker = Buffer.from([1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);

export function createOfficeFileAttachment(name: string, data: Uint8Array): Uint8Array {
    const fallback = Buffer.from(name.replace(/[^\x20-\x7e]/gu, '_') + '\0', 'ascii');
    const original = Buffer.from(name, 'utf16le');
    const header = Buffer.alloc(2);
    header.writeUInt16LE(2);
    const type = Buffer.alloc(4);
    type.writeUInt16LE(3, 2);
    const unicodeName = Buffer.concat([uint32(original.byteLength / 2), original]);
    const nativeData = Buffer.concat([
        header, fallback, fallback, type, uint32(fallback.byteLength), fallback,
        uint32(data.byteLength), data, unicodeName, unicodeName, unicodeName,
    ]);
    const container = CFB.utils.cfb_new({ CLSID: packageClassId });
    CFB.utils.cfb_add(container, '\x01Ole', oleMarker);
    CFB.utils.cfb_add(container, '\x01Ole10Native', Buffer.concat([uint32(nativeData.byteLength), nativeData]));
    CFB.utils.cfb_del(container, '\x01Sh33tJ5');
    const output: unknown = CFB.write(container, { type: 'buffer' });
    if (!(output instanceof Uint8Array)) throw new TypeError('Compound file writer did not return bytes');
    return Buffer.from(output);
}

function uint32(value: number): Buffer {
    const buffer = Buffer.alloc(4);
    buffer.writeUInt32LE(value);
    return buffer;
}

export function readOfficeFileAttachment(input: Uint8Array): { name:string; bytes:Uint8Array } | undefined {
    const limit = 20 * 1024 * 1024;
    if (input.byteLength < 512 || input.byteLength > limit + 2 * 1024 * 1024) return;
    const source = Buffer.from(input);
    if (source.subarray(0,8).toString('hex') !== 'd0cf11e0a1b11ae1') return;
    try {
        const container = CFB.read(source,{type:'buffer'});
        if (container.FileIndex[0]?.clsid?.toLowerCase() !== packageClassId) return;
        const stream = CFB.find(container,'\x01Ole10Native');
        if (!stream || !stream.content) return;
        const buffer = Buffer.from(stream.content);
        if (buffer.length < 20 || buffer.readUInt32LE(0) !== buffer.length-4 || buffer.readUInt16LE(4) !== 2) return;
        const firstEnd = buffer.indexOf(0,6);
        if (firstEnd <= 6 || firstEnd-6 > 255) return;
        const secondEnd = buffer.indexOf(0,firstEnd+1);
        if (secondEnd <= firstEnd || secondEnd-firstEnd > 1_024 || secondEnd+9 > buffer.length) return;
        const tempSize = buffer.readUInt32LE(secondEnd+5);
        const sizeOffset = secondEnd+9+tempSize;
        if (tempSize>1_024 || sizeOffset+4>buffer.length) return;
        const size = buffer.readUInt32LE(sizeOffset), from = sizeOffset+4, end = from+size;
        if (size>limit || end>buffer.length) return;
        let name=buffer.toString('ascii',6,firstEnd);
        if (end+4 <= buffer.length) {
            const length=buffer.readUInt32LE(end);
            if (length>0 && length<=255 && end+4+length*2<=buffer.length) name=buffer.toString('utf16le',end+4,end+4+length*2);
        }
        if (!name.trim() || name.length>255 || !name.isWellFormed() || /[\\/\x00-\x1f\x7f\uFFFE\uFFFF]/u.test(name)
            || name==='.' || name==='..') return;
        return {name,bytes:buffer.subarray(from,end)};
    } catch { return undefined }
}
