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
import type { XlsxFormulaGridMutation, XlsxFormulaGridRewriteOptions } from './spreadsheetTypes.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { rewriteXlsxFormulaGridReferences } from './formulaReferences.js';

export function createXlsxReferenceTransform(mutation: XlsxFormulaGridMutation, options: XlsxFormulaGridRewriteOptions = {}) {
    validateXlsxGridMutation(mutation);
    const frozenMutation = Object.freeze({ ...mutation });
    return Object.freeze({
        mutation: frozenMutation,
        coordinate: (coordinate: number) => transformXlsxGridCoordinate(coordinate, frozenMutation),
        interval: (start: number, end: number) => transformXlsxGridInterval(start, end, frozenMutation),
        range: (value: string) => transformXlsxCellRange(value, frozenMutation),
        sequence: (value: string) => transformXlsxReferenceSequence(value, frozenMutation),
        formula: (value: string, formulaOptions: XlsxFormulaGridRewriteOptions = {}) => rewriteXlsxFormulaGridReferences(value, frozenMutation, {
            ...(options.targetSheetName ? { targetSheetName: options.targetSheetName } : {}),
            transformUnqualified: formulaOptions.transformUnqualified ?? options.transformUnqualified ?? true,
        }),
        zeroBasedCoordinate: (coordinate: number) => transformXlsxZeroBasedCoordinate(coordinate, frozenMutation),
        zeroBasedInterval: (min: number, max: number, maximum: number) => transformXlsxZeroBasedInterval(min, max, maximum, frozenMutation),
    });
}

export function transformXlsxGridCoordinate(coordinate: number, mutation: XlsxFormulaGridMutation) {
    validateXlsxGridMutation(mutation);
    if (!Number.isSafeInteger(coordinate) || coordinate < 1)
        throw new RangeError(`XLSX grid coordinate must be a positive safe integer: ${coordinate}`);
    if (mutation.mutation === 'move')
        return reorderedCoordinate(coordinate, mutation);
    if (mutation.mutation === 'insert')
        return coordinate >= mutation.start ? coordinate + mutation.count : coordinate;
    const end = mutation.start + mutation.count - 1;
    if (coordinate < mutation.start)
        return coordinate;
    if (coordinate <= end)
        return undefined;
    return coordinate - mutation.count;
}

// A formula pointing at an occupied destination remains a reference to that
// address. The old cell, axis formatting and its handle must instead retire.
export function transformXlsxGridItem(index: number, mutation: XlsxFormulaGridMutation) {
    const next = transformXlsxGridCoordinate(index,mutation);
    if (mutation.mutation === 'move' && mutation.before!==undefined && mutation.overwrite && next === index && mutation.before !== mutation.start
        && index >= mutation.before && index < mutation.before + mutation.count) return undefined;
    return next;
}

export function transformXlsxGridInterval(start: number, end: number, mutation: XlsxFormulaGridMutation) {
    validateXlsxGridMutation(mutation);
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 1 || start > end)
        throw new RangeError(`XLSX grid interval is invalid: ${start}:${end}`);
    if (mutation.mutation === 'move') {
        if (mutation.overwrite) {
            const sourceEnd = mutation.start + mutation.count - 1;
            if (end < mutation.start || start > sourceEnd) return Object.freeze({start,end});
            if (start >= mutation.start && end <= sourceEnd) {
                const delta = mutation.before - mutation.start;
                return Object.freeze({start:start+delta,end:end+delta});
            }
            if (start <= mutation.before && end >= mutation.before + mutation.count - 1) return Object.freeze({start,end});
            throw new Error('行列覆盖会将已有引用拆成多个区域。');
        }
        const edges = [...new Set([start, end + 1, mutation.start, mutation.start + mutation.count, mutation.before])]
            .filter(edge => edge >= start && edge <= end + 1).sort((left, right) => left - right);
        const spans = edges.slice(0, -1).map((edge,index) => {
            const first = reorderedCoordinate(edge,mutation);
            return { start:first, end:first + itemAt(edges, index + 1) - edge - 1 };
        });
        const first = Math.min(...spans.map(span => span.start));
        const last = Math.max(...spans.map(span => span.end));
        if (last - first !== end - start)
            throw new Error('行列重排会将已有引用拆成多个区域。');
        return Object.freeze({ start:first, end:last });
    }
    if (mutation.mutation === 'insert') {
        if (mutation.start <= start)
            return Object.freeze({ start: start + mutation.count, end: end + mutation.count });
        if (mutation.start <= end)
            return Object.freeze({ start, end: end + mutation.count });
        return Object.freeze({ start, end });
    }
    const deletedEnd = mutation.start + mutation.count - 1;
    if (end < mutation.start)
        return Object.freeze({ start, end });
    if (start > deletedEnd)
        return Object.freeze({ start: start - mutation.count, end: end - mutation.count });
    const survivesBefore = start < mutation.start;
    const survivesAfter = end > deletedEnd;
    if (!survivesBefore && !survivesAfter)
        return undefined;
    return Object.freeze({
        start: survivesBefore ? start : mutation.start,
        end: survivesAfter ? end - mutation.count : mutation.start - 1,
    });
}

export function transformXlsxCellRange(value: string, mutation: XlsxFormulaGridMutation) {
    const range = parseXlsxCellRangeReference(value.replaceAll('$', ''));
    const interval = mutation.axis === 'row'
        ? transformXlsxGridInterval(range.start.row, range.end.row, mutation)
        : transformXlsxGridInterval(range.start.column, range.end.column, mutation);
    if (!interval)
        return undefined;
    const start = { ...range.start, [mutation.axis]: interval.start };
    const end = { ...range.end, [mutation.axis]: interval.end };
    const startCell = formatXlsxCellReference(start);
    const endCell = formatXlsxCellReference(end);
    return Object.freeze({
        reference: startCell === endCell ? startCell : `${startCell}:${endCell}`,
        startCell,
        endCell,
        start: Object.freeze(start),
        end: Object.freeze(end),
    });
}

export function transformXlsxReferenceSequence(value: string, mutation: XlsxFormulaGridMutation) {
    if (typeof value !== 'string')
        throw new TypeError('XLSX reference sequence must be a string');
    return Object.freeze(value.trim().split(/\s+/u).filter(Boolean).flatMap((reference) => {
        const transformed = transformXlsxCellRange(reference, mutation);
        return transformed ? [transformed.reference] : [];
    }));
}

export function transformXlsxZeroBasedCoordinate(coordinate: number, mutation: XlsxFormulaGridMutation) {
    validateXlsxGridMutation(mutation);
    if (!Number.isSafeInteger(coordinate) || coordinate < 0)
        throw new RangeError(`XLSX zero-based coordinate is invalid: ${coordinate}`);
    if (mutation.mutation === 'move')
        return reorderedCoordinate(coordinate + 1, mutation) - 1;
    const start = mutation.start - 1;
    if (mutation.mutation === 'insert')
        return coordinate >= start ? coordinate + mutation.count : coordinate;
    const end = start + mutation.count - 1;
    if (coordinate < start)
        return coordinate;
    if (coordinate <= end)
        return start;
    return coordinate - mutation.count;
}

export function transformXlsxZeroBasedInterval(min: number, max: number, maximum: number, mutation: XlsxFormulaGridMutation) {
    validateXlsxGridMutation(mutation);
    if (![min, max, maximum].every(Number.isSafeInteger) || min < 0 || min > max || max > maximum)
        throw new RangeError(`XLSX zero-based interval is invalid: ${min}:${max}/${maximum}`);
    if (mutation.mutation === 'move') {
        const interval = transformXlsxGridInterval(min + 1,max + 1,mutation);
        if (!interval) throw new RangeError('XLSX move deleted the entire interval');
        return Object.freeze({ min:interval.start - 1, max:interval.end - 1 });
    }
    const start = mutation.start - 1;
    const fullTail = max === maximum;
    if (mutation.mutation === 'insert') {
        if (start < min)
            return Object.freeze({ min: Math.min(maximum, min + mutation.count), max: fullTail ? maximum : Math.min(maximum, max + mutation.count) });
        if (start <= max)
            return Object.freeze({ min, max: fullTail ? maximum : Math.min(maximum, max + mutation.count) });
        return Object.freeze({ min, max });
    }
    const end = start + mutation.count - 1;
    if (end < min)
        return Object.freeze({ min: Math.max(0, min - mutation.count), max: fullTail ? maximum : Math.max(0, max - mutation.count) });
    if (start > max)
        return Object.freeze({ min, max });
    const nextMin = min < start ? min : start;
    const nextMax = fullTail ? maximum : max > end ? max - mutation.count : Math.max(nextMin, start - 1);
    return Object.freeze({ min: Math.min(nextMin, nextMax), max: Math.max(nextMin, nextMax) });
}

type ValidMutation = XlsxFormulaGridMutation & ({mutation:'move';before:number}|{mutation:'insert'|'delete'});
export function validateXlsxGridMutation(mutation: XlsxFormulaGridMutation):asserts mutation is ValidMutation {
    if (!mutation || (mutation.axis !== 'row' && mutation.axis !== 'column'))
        throw new TypeError('XLSX grid mutation axis is invalid');
    if (mutation.mutation !== 'insert' && mutation.mutation !== 'delete' && mutation.mutation !== 'move')
        throw new TypeError('XLSX grid mutation operation is invalid');
    if (!Number.isSafeInteger(mutation.start) || mutation.start < 1
        || !Number.isSafeInteger(mutation.count) || mutation.count < 1)
        throw new RangeError('XLSX grid mutation start and count must be positive safe integers');
    if (mutation.mutation === 'move' && (mutation.before===undefined || !Number.isSafeInteger(mutation.before) || mutation.before < 1))
        throw new RangeError('XLSX grid move destination must be a positive safe integer');
}

function reorderedCoordinate(index: number, {start,count,before,overwrite}: XlsxFormulaGridMutation & {before:number}) {
    const after = start + count;
    if (overwrite) return index >= start && index < after ? before + index - start : index;
    if (before >= start && before <= after) return index;
    if (index >= start && index < after) return (before < start ? before : before - count) + index - start;
    if (index >= before && index < start) return index + count;
    if (index >= after && index < before) return index - count;
    return index;
}
