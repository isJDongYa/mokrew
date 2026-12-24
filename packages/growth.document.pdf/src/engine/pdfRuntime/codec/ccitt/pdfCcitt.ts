import type { PdfCcittDecodeParams } from '../../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfCcittParams } from './pdfCcittParams.js';
import { decodeCcitt1DRow, decodeCcitt2DRow, readCcittBlockEnd, readCcittEol, seekCcittEol } from './pdfCcittRows.js';
import { CcittBitReader } from './pdfCcittTypes.js';

function ccittWhiteRow(params: PdfCcittDecodeParams, bytes: number) {
    const row = Buffer.alloc(bytes, params.blackIs1 ? 0 : 255);
    const partial = params.columns & 7;
    if (partial) row[bytes - 1]! &= 0xff << (8 - partial);
    return { row, changes: [] };
}

function remainingFaxPadding(reader: CcittBitReader, length: number) {
    const bits = length - reader.offset;
    return bits < 8 && (reader.data.at(-1)! & ((1 << bits) - 1)) === 0;
}

export function decodePdfCcittFaxData(data: Buffer, dict: PdfDictValue, maxOutputBytes = 256 * 1024 * 1024): Buffer {
    const params = decodePdfCcittParams(dict);
    const height = dict.entries.Height;
    const imageHeight = Number.isSafeInteger(height) && (height! as number) > 0 ? height : 0;
    const rowCount = params.endOfBlock ? Infinity : params.rows || imageHeight || Infinity;
    const damageLimit = params.k >= 0 && params.endOfLine ? params.damagedRowsBeforeError! : 0;
    const rowBytes = Math.ceil(params.columns / 8);
    const budgetRows = Math.floor(maxOutputBytes / rowBytes);
    if (budgetRows < 1 || (imageHeight! as number) > budgetRows ||
        (Number.isFinite(rowCount) && (rowCount as number) > budgetRows)) throw new RangeError('PDF CCITT raster exceeds the resource budget');
    const reader = new CcittBitReader(data);
    const length = data.length * 8;
    const rows: Buffer[] = [];
    let referenceChanges: number[] = [];
    let damage = 0;
    let previousDamaged = false;
    let blockEnd = false;
    for (let index = 0; index < (rowCount as number) && reader.offset < length; index += 1) {
        if (params.encodedByteAlign) reader.alignToByte();
        if (reader.offset >= length || remainingFaxPadding(reader,length)) break;
        if (params.endOfBlock && readCcittBlockEnd(reader,params.k)) {
            blockEnd = true;
            break;
        }
        if (index >= budgetRows) throw new RangeError('PDF CCITT raster exceeds the resource budget');
        const start = reader.offset;
        let line: { row: Buffer | undefined; changes: number[] };
        let damaged = false;
        try {
            const hasEol = params.k >= 0 && readCcittEol(reader);
            if (params.endOfLine && params.k >= 0 && !hasEol) throw new Error('Missing CCITT Fax end-of-line marker');
            const tag = params.k > 0 ? reader.readBit() : undefined;
            if (tag === null) throw new Error('Unexpected end of CCITT Fax stream');
            line = params.k === 0 || tag === 1
                ? decodeCcitt1DRow(reader, params)
                : decodeCcitt2DRow(reader, params, referenceChanges);
        } catch (error) {
            const reachedEnd = reader.offset >= length;
            if (damage >= damageLimit) {
                if (reachedEnd && (imageHeight! as number) > rows.length) throw new Error('Truncated CCITT Fax raster', {cause:error});
                throw error;
            }
            reader.bitOffset = start;
            readCcittEol(reader);
            if (!seekCcittEol(reader)) throw error;
            line = index > 0 && !previousDamaged
                ? { row:rows[index - 1], changes:referenceChanges }
                : ccittWhiteRow(params,rowBytes);
            damage += 1;
            damaged = true;
        }
        rows.push(line.row!);
        referenceChanges = line.changes;
        previousDamaged = damaged;
    }
    // A standalone encoded stream can declare /Rows without /Height.
    // With /EndOfBlock false, padding is not a substitute for missing rows.
    if ((imageHeight! as number) > rows.length || (Number.isFinite(rowCount) && rows.length<(rowCount as number)))
        throw new Error('Truncated CCITT Fax raster');
    if ((imageHeight! as number) > 0 && rows.length > (imageHeight! as number)) throw new Error('CCITT Fax raster exceeds its image height');
    if (params.requiresEndOfBlock && !blockEnd) throw new Error('Missing CCITT Fax end-of-block marker');
    return Buffer.concat(rows as Uint8Array[]);
}
