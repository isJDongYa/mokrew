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
import type { DecodedCcittRow, PdfCcittDecodeParams } from '../../pdfTypes.js';
import type { CcittBitReader } from './pdfCcittTypes.js';
import { readCcitt2DMode, readCcittRunLength, } from './pdfCcittTables.js';
export function readCcittEol(reader: CcittBitReader) {
    const start = reader.offset;
    let bit: number | null;
    let zeroCount = 0;
    while ((bit = reader.readBit()) === 0) zeroCount += 1;
    if (bit === 1 && zeroCount >= 11) return true;
    reader.bitOffset = start;
    return false;
}
export function seekCcittEol(reader: CcittBitReader) {
    let zeros = 0;
    let bit: number | null;
    while ((bit = reader.readBit()) !== null) {
        if (bit === 0) zeros += 1;
        else if (zeros >= 11) {
            reader.bitOffset -= zeros + 1;
            return true;
        } else zeros = 0;
    }
    return false;
}
export function readCcittBlockEnd(reader: CcittBitReader, k: number) {
    const start = reader.offset;
    const markers = k < 0 ? 2 : 6;
    for (let index = 0; index < markers; index += 1) {
        if (readCcittEol(reader) && (k <= 0 || reader.readBit() === 1)) continue;
        reader.bitOffset = start;
        return false;
    }
    return true;
}
function writeRun(row: Buffer, start: number, end: number, black: boolean, blackIs1: boolean): void {
    for (let pixel = Math.max(0, start); pixel < end; pixel += 1) {
        writePixel(row, pixel, black, blackIs1);
    }
}
function writePixel(row: Buffer, x: number, black: boolean, blackIs1: boolean): void {
    const bitValue = black ? blackIs1 : !blackIs1;
    if (!bitValue) {
        return;
    }
    row[x >> 3] = (row[x >> 3] ?? 0) | (0x80 >> (x & 7));
}
export function decodeCcitt1DRow(reader: CcittBitReader, params: PdfCcittDecodeParams): DecodedCcittRow {
    const row = Buffer.alloc(Math.ceil(params.columns / 8));
    const changes: number[] = [];
    let x = 0;
    let black = false;
    while (x < params.columns) {
        const runLength = readCcittRunLength(reader, black);
        const end = x + runLength;
        if (end > params.columns) throw new Error('CCITT Fax run exceeds its scan line');
        writeRun(row, x, end, black, params.blackIs1);
        if (end < params.columns) {
            changes.push(end);
        }
        x += runLength;
        black = !black;
    }
    return { row, changes };
}
function colorAfterChangeIndex(changeIndex: number): boolean {
    return changeIndex % 2 === 0;
}
function findB1(referenceChanges: number[], a0: number, currentBlack: boolean, columns: number): number {
    for (let index = 0; index < referenceChanges.length; index += 1) {
        const change = referenceChanges[index] ?? columns;
        if (change < a0) {
            continue;
        }
        if (change === a0 && change !== 0) {
            continue;
        }
        if (colorAfterChangeIndex(index) !== currentBlack) {
            return change;
        }
    }
    return columns;
}
function findNextChange(referenceChanges: number[], after: number, columns: number): number {
    return referenceChanges.find((change) => change > after) ?? columns;
}
export function decodeCcitt2DRow(reader: CcittBitReader, params: PdfCcittDecodeParams, referenceChanges: number[]): DecodedCcittRow {
    const row = Buffer.alloc(Math.ceil(params.columns / 8));
    const changes: number[] = [];
    let a0 = 0;
    let black = false;
    const appendChangingRun = (end: number) => {
        const clampedEnd = Math.max(0, Math.min(params.columns, end));
        writeRun(row, a0, clampedEnd, black, params.blackIs1);
        if (clampedEnd < params.columns) {
            changes.push(clampedEnd);
        }
        a0 = clampedEnd;
        black = !black;
    };
    while (a0 < params.columns) {
        const mode = readCcitt2DMode(reader);
        if (mode.kind === 'pass') {
            const b1 = findB1(referenceChanges, a0, black, params.columns);
            const b2 = findNextChange(referenceChanges, b1, params.columns);
            writeRun(row, a0, b2, black, params.blackIs1);
            a0 = Math.min(params.columns, b2);
        }
        else if (mode.kind === 'horizontal') {
            const firstRun = readCcittRunLength(reader, black);
            appendChangingRun(a0 + firstRun);
            const secondRun = readCcittRunLength(reader, black);
            appendChangingRun(a0 + secondRun);
        }
        else {
            const b1 = findB1(referenceChanges, a0, black, params.columns);
            appendChangingRun(b1 + mode.offset);
        }
    }
    return { row, changes };
}
