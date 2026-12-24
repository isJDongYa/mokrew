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
import type { XlsxCellRangeReference, XlsxCellReference } from '../opc/ooxml/officeTypes.js';
export const MAX_XLSX_ROW = 1_048_576;
export const MAX_XLSX_COLUMN = 16_384;
export function parseXlsxCellReference(value: string): XlsxCellReference {
    const match = /^([A-Z]+)([1-9]\d*)$/iu.exec(value.trim());
    if (!match)
        throw new TypeError(`Invalid XLSX cell reference: ${value}`);
    let column = 0;
    for (const character of itemAt(match, 1).toUpperCase())
        column = column * 26 + character.charCodeAt(0) - 64;
    const row = Number.parseInt(itemAt(match, 2), 10);
    if (column < 1 || column > MAX_XLSX_COLUMN || row < 1 || row > MAX_XLSX_ROW) {
        throw new RangeError(`XLSX cell reference is outside A1:XFD1048576: ${value}`);
    }
    return Object.freeze({ column, row });
}
export function formatXlsxCellReference(reference: XlsxCellReference): string {
    if (!Number.isSafeInteger(reference.column)
        || !Number.isSafeInteger(reference.row)
        || reference.column < 1
        || reference.column > MAX_XLSX_COLUMN
        || reference.row < 1
        || reference.row > MAX_XLSX_ROW) {
        throw new RangeError(`XLSX cell coordinate is outside A1:XFD1048576: ${reference.column},${reference.row}`);
    }
    let column = reference.column;
    let name = '';
    while (column > 0) {
        const remainder = (column - 1) % 26;
        name = String.fromCharCode(65 + remainder) + name;
        column = Math.floor((column - 1) / 26);
    }
    return `${name}${reference.row}`;
}
export function parseXlsxCellRangeReference(value: string): XlsxCellRangeReference {
    const raw = value.trim();
    const parts = raw.split(':');
    if (parts.length > 2 || parts.some((part) => !part)) {
        throw new TypeError(`Invalid XLSX cell range: ${value}`);
    }
    const first = itemAt(parts, 0);
    const start = parseXlsxCellReference(first);
    const end = parseXlsxCellReference(parts[1] ?? first);
    if (start.column > end.column || start.row > end.row) {
        throw new RangeError(`XLSX cell range is reversed: ${value}`);
    }
    const startCell = formatXlsxCellReference(start);
    const endCell = formatXlsxCellReference(end);
    return Object.freeze({
        reference: startCell === endCell ? startCell : `${startCell}:${endCell}`,
        startCell,
        endCell,
        start,
        end,
    });
}
export function parseXlsxSequenceOfReferences(value: string): readonly string[] {
    const references = value.trim().split(/\s+/u).filter(Boolean).map((reference) => parseXlsxCellRangeReference(reference).reference);
    if (references.length === 0)
        throw new TypeError('XLSX sequence of references must not be empty');
    return Object.freeze(references);
}
