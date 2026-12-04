// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/referenceTransform.mjs
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { rewriteXlsxFormulaGridReferences } from './formulaReferences.js';

export function createXlsxReferenceTransform(mutation, options = {}) {
    validateXlsxGridMutation(mutation);
    const frozenMutation = Object.freeze({ ...mutation });
    return Object.freeze({
        mutation: frozenMutation,
        coordinate: (coordinate) => transformXlsxGridCoordinate(coordinate, frozenMutation),
        interval: (start, end) => transformXlsxGridInterval(start, end, frozenMutation),
        range: (value) => transformXlsxCellRange(value, frozenMutation),
        sequence: (value) => transformXlsxReferenceSequence(value, frozenMutation),
        formula: (value, formulaOptions = {}) => rewriteXlsxFormulaGridReferences(value, frozenMutation, {
            ...(options.targetSheetName ? { targetSheetName: options.targetSheetName } : {}),
            transformUnqualified: formulaOptions.transformUnqualified ?? options.transformUnqualified ?? true,
        }),
        zeroBasedCoordinate: (coordinate) => transformXlsxZeroBasedCoordinate(coordinate, frozenMutation),
        zeroBasedInterval: (min, max, maximum) => transformXlsxZeroBasedInterval(min, max, maximum, frozenMutation),
    });
}

export function transformXlsxGridCoordinate(coordinate, mutation) {
    validateXlsxGridMutation(mutation);
    if (!Number.isSafeInteger(coordinate) || coordinate < 1)
        throw new RangeError(`XLSX grid coordinate must be a positive safe integer: ${coordinate}`);
    if (mutation.mutation === 'insert')
        return coordinate >= mutation.start ? coordinate + mutation.count : coordinate;
    const end = mutation.start + mutation.count - 1;
    if (coordinate < mutation.start)
        return coordinate;
    if (coordinate <= end)
        return undefined;
    return coordinate - mutation.count;
}

export function transformXlsxGridInterval(start, end, mutation) {
    validateXlsxGridMutation(mutation);
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 1 || start > end)
        throw new RangeError(`XLSX grid interval is invalid: ${start}:${end}`);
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

export function transformXlsxCellRange(value, mutation) {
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

export function transformXlsxReferenceSequence(value, mutation) {
    if (typeof value !== 'string')
        throw new TypeError('XLSX reference sequence must be a string');
    return Object.freeze(value.trim().split(/\s+/u).filter(Boolean).flatMap((reference) => {
        const transformed = transformXlsxCellRange(reference, mutation);
        return transformed ? [transformed.reference] : [];
    }));
}

export function transformXlsxZeroBasedCoordinate(coordinate, mutation) {
    validateXlsxGridMutation(mutation);
    if (!Number.isSafeInteger(coordinate) || coordinate < 0)
        throw new RangeError(`XLSX zero-based coordinate is invalid: ${coordinate}`);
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

export function transformXlsxZeroBasedInterval(min, max, maximum, mutation) {
    validateXlsxGridMutation(mutation);
    if (![min, max, maximum].every(Number.isSafeInteger) || min < 0 || min > max || max > maximum)
        throw new RangeError(`XLSX zero-based interval is invalid: ${min}:${max}/${maximum}`);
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

export function validateXlsxGridMutation(mutation) {
    if (!mutation || (mutation.axis !== 'row' && mutation.axis !== 'column'))
        throw new TypeError('XLSX grid mutation axis is invalid');
    if (mutation.mutation !== 'insert' && mutation.mutation !== 'delete')
        throw new TypeError('XLSX grid mutation operation is invalid');
    if (!Number.isSafeInteger(mutation.start) || mutation.start < 1
        || !Number.isSafeInteger(mutation.count) || mutation.count < 1)
        throw new RangeError('XLSX grid mutation start and count must be positive safe integers');
}
