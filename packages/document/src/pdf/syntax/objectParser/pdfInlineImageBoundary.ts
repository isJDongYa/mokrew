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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import { inflateSync } from 'node:zlib';
import { pdfStreamOutputLimit } from '../../filters/pdfStreamLimits.js';
import { isPdfName } from '../pdfValues.js';
import { isPdfDelimiter, isPdfWhitespace } from './pdfObjectParserChars.js';

function rawInlineImageLength(entries: Record<string, unknown>): number | undefined {
    const width = entries.Width ?? entries.W;
    const height = entries.Height ?? entries.H;
    const mask = (entries.ImageMask ?? entries.IM) === true;
    const bits = mask ? 1 : entries.BitsPerComponent ?? entries.BPC;
    const color = entries.ColorSpace ?? entries.CS;
    const components: readonly unknown[] | undefined = isList(color) ? color : undefined;
    const descriptor = components ? components[0] : color;
    const colorName = isPdfName(descriptor) ? descriptor.value : '';
    const channels = mask || ['DeviceGray', 'G', 'Indexed', 'I'].includes(colorName) ? 1
        : ['DeviceRGB', 'RGB'].includes(colorName) ? 3 : ['DeviceCMYK', 'CMYK'].includes(colorName) ? 4 : 0;
    if (typeof width !== 'number' || typeof height !== 'number' || typeof bits !== 'number' ||
        !Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0 ||
        ![1, 2, 4, 8, 16].includes(bits) || channels === 0) return undefined;
    const length = Math.ceil(width * channels * bits / 8) * height;
    return Number.isSafeInteger(length) ? length : undefined;
}

// Binary data may contain a whitespace-delimited EI. Only the bytes consumed
// by the first compression filter determine the end of a supported image.
// Grow probes geometrically so small images do not copy the rest of the page.
function flateEnd(text:string,start:number) {
    const remaining=text.length-start;
    for (let length=Math.min(4096,remaining);length>0;length=Math.min(remaining,length*2)) {
        try {
            const result: object = inflateSync(Buffer.from(text.slice(start,start+length),'latin1'), {
                info:true,maxOutputLength:pdfStreamOutputLimit(length).maximum,
            });
            if (!('engine' in result) || !result.engine || typeof result.engine !== 'object'
                || !('bytesWritten' in result.engine) || typeof result.engine.bytesWritten !== 'number'
                || !('buffer' in result) || !Buffer.isBuffer(result.buffer)) return;
            const used=result.engine.bytesWritten;
            if (result.buffer.length>pdfStreamOutputLimit(used).maximum) return;
            return start+used;
        } catch (error) {
            if (length===remaining || !(error instanceof Error) || !('code' in error) || error.code!=='Z_BUF_ERROR') return;
        }
    }
    return undefined;
}

function jpegEnd(text:string,start:number) {
    const at=(offset:number)=>text.charCodeAt(offset);
    if (at(start)!==0xff || at(start+1)!==0xd8) return;
    let position=start+2,scan=false;
    while (position<text.length) {
        if (scan) {
            position=text.indexOf('\xff',position);
            if (position<0) return;
        }
        if (at(position)!==0xff) return;
        while (at(position)===0xff) position++;
        const marker=at(position++);
        if (marker===0xd9) return position;
        if (marker===0x01 || (scan && (marker===0 || marker>=0xd0 && marker<=0xd7))) continue;
        const length=at(position)*256+at(position+1);
        if (!(length>=2)) return;
        position+=length;
        scan=marker===0xda;
    }
    return undefined;
}

export function findPdfInlineImageBoundary(text: string, start: number, entries: Record<string, unknown>):
    { dataEnd: number; endOperator: number } | undefined {
    const hasEndOperatorAt = (position: number) => text.startsWith('EI', position) &&
        isPdfWhitespace(text[position - 1] ?? ' ') && isPdfDelimiter(text[position + 2] ?? ' ');
    const checkDataEnd = (dataEnd: number) => {
        if (dataEnd > text.length) return undefined;
        let endOperator = dataEnd;
        while (endOperator < text.length && isPdfWhitespace(itemAt(text, endOperator))) endOperator++;
        return hasEndOperatorAt(endOperator) ? { dataEnd, endOperator } : undefined;
    };
    const filters = entries.Filter ?? entries.F;
    const chain: readonly unknown[] | undefined = isList(filters) ? filters : undefined;
    const first = chain ? chain[0] : filters;
    const filter = isPdfName(first) ? first.value : undefined;
    if (!filter) {
        const length = rawInlineImageLength(entries);
        if (length !== undefined) return checkDataEnd(start + length);
    }
    if (filter==='Fl' || filter==='FlateDecode' || filter==='DCT' || filter==='DCTDecode') {
        const end=filter==='Fl' || filter==='FlateDecode' ? flateEnd(text,start) : jpegEnd(text,start);
        return end===undefined ? undefined : checkDataEnd(end);
    }
    if (filter === 'AHx' || filter === 'ASCIIHexDecode' || filter === 'A85' || filter === 'ASCII85Decode') {
        const marker = filter === 'AHx' || filter === 'ASCIIHexDecode' ? '>' : '~>';
        const position = text.indexOf(marker, start);
        if (position >= 0) {
            const exact = checkDataEnd(position + marker.length);
            if (exact) return exact;
        }
    }
    if (filter === 'RL' || filter === 'RunLengthDecode') {
        for (let offset = start; offset < text.length;) {
            const header = text.charCodeAt(offset++);
            if (header === 128) {
                const exact = checkDataEnd(offset);
                if (exact) return exact;
                break;
            }
            offset += header < 128 ? header + 1 : 1;
        }
    }
    for (let position = text.indexOf('EI', start); position >= 0; position = text.indexOf('EI', position + 2)) {
        if (!hasEndOperatorAt(position)) continue;
        const dataEnd = position <= start ? start : text.slice(position - 2, position) === '\r\n' ? position - 2 : position - 1;
        return { dataEnd, endOperator: position };
    }
    return undefined;
}
