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
import { isList } from './array.js';
import type { XlsxDateSystem, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { xlsxQuotedItems } from '@mokrew/xlsx-shared/validation-list';
import { xlsxSerialToDateTime } from './dateSerial.js';
import { parseXlsxCellRangeReference, parseXlsxCellReference } from './cellReference.js';

export type Scalar = import('./spreadsheetTypes.js').XlsxDurationInput | import('./spreadsheetTypes.js').XlsxTimeOfDayInput | string | number | boolean | null | undefined | {kind:'error';code?:string};
type Rule = import('./spreadsheetTypes.js').XlsxDataValidationModel;
type Condition = Partial<import('./spreadsheetTypes.js').XlsxConditionalFormattingRuleModel>;
type DatePoint = {year:number;month:number;day:number};
type Context = {evaluateFormula?:(expression:string,value?:Scalar)=>Scalar;resolveList?:(expression:string)=>readonly Scalar[]|undefined;
    weekStartsOn?:number;todaySerial?:number;dateSystem?:XlsxDateSystem;values?:readonly Scalar[]};
type Verdict = Readonly<{valid:true;reason?:undefined}|{valid:false;reason:string}>;
const numeric = (value:Scalar):value is number=>typeof value==='number'&&Number.isFinite(value);

export class XlsxDataValidationInputError extends Error {
    readonly cell: string;
    readonly reason: string;
    readonly validationId: string;
    readonly errorStyle: string;
    constructor({ cell, reason, rule }: {cell:string;reason:string;rule:Rule}) {
        const title = rule.errorTitle?.trim();
        const detail = rule.error?.trim();
        super([title || 'XLSX data validation rejected the input', detail, `Cell ${cell}`].filter(Boolean).join(': '));
        this.name = 'XlsxDataValidationInputError';
        this.cell = cell;
        this.reason = reason;
        this.validationId = rule.id;
        this.errorStyle = rule.errorStyle ?? 'stop';
    }
}

/** Enforces rules whose persisted error policy is a blocking stop dialog. */
export function enforceXlsxDataValidationInputs(worksheet: XlsxWorksheetModel, inputs: readonly {formula?:{kind:string};reference:XlsxCellReference|string;value:Scalar}[], context: Context = {}) {
    if (!worksheet || !isList(worksheet.dataValidations))
        throw new TypeError('XLSX worksheet validation requires a parsed worksheet model');
    if (!isList(inputs))
        throw new TypeError('XLSX worksheet validation inputs must be an array');
    for (const input of inputs) {
        if (input.formula)
            continue;
        const coordinate = typeof input.reference === 'string'
            ? parseXlsxCellReference(input.reference) : input.reference;
        const cell = cellAddress(coordinate);
        for (const rule of worksheet.dataValidations) {
            if (!rule.showErrorMessage || (rule.errorStyle ?? 'stop') !== 'stop'
                || !rule.ranges.some((range) => rangeContains(range, coordinate))) {
                continue;
            }
            const result = evaluateXlsxDataValidation(rule, input.value, context);
            if (!result.valid && !['list-source-unavailable', 'formula-not-calculated', 'constraint-unavailable'].includes(result.reason))
                throw new XlsxDataValidationInputError({ cell, reason: result.reason, rule });
        }
    }
}

/** Evaluates a persisted validation rule against one proposed scalar value. */
export function evaluateXlsxDataValidation(rule: Partial<Rule>, value: Scalar, context: Context = {}):Verdict {
    if (!rule || typeof rule !== 'object')
        throw new TypeError('XLSX validation rule must be an object');
    if (rule.type === 'none') return Object.freeze({ valid: true });
    const blank = value === null || value === undefined || value === '';
    if (blank)
        return Object.freeze(rule.allowBlank ? { valid: true } : { valid: false, reason: 'blank-not-allowed' });
    if (rule.type === 'list') {
        const allowed = validationList(rule, context);
        if (!allowed)
            return Object.freeze({ valid: false, reason: 'list-source-unavailable' });
        return verdict(allowed.some((candidate) => String(candidate).toLocaleLowerCase('und') === String(value).toLocaleLowerCase('und')), 'not-in-list');
    }
    if (rule.type === 'custom') {
        if (typeof context.evaluateFormula !== 'function')
            return Object.freeze({ valid: false, reason: 'formula-not-calculated' });
        const result = context.evaluateFormula(rule.formula1 ?? rule.listText ?? '', value);
        return result === undefined ? verdict(false, 'formula-not-calculated') : verdict(Boolean(result), 'custom-formula-false');
    }
    let candidate: number;
    if (rule.type === 'textLength')
        candidate = String(value).length;
    else {
        // Do not let JS coerce a Boolean or whitespace into an integer.
        candidate = typeof value === 'number' ? value
            : typeof value === 'string' && value.trim() ? Number(value) : NaN;
        if (!Number.isFinite(candidate))
            return Object.freeze({ valid: false, reason: 'not-numeric' });
        if (rule.type === 'whole' && !Number.isInteger(candidate))
            return Object.freeze({ valid: false, reason: 'not-whole' });
    }
    const first = formulaScalar(rule.formula1, context);
    const second = formulaScalar(rule.formula2, context);
    if (first === undefined || (['between', 'notBetween'].includes(rule.operator ?? 'between') && second === undefined))
        return Object.freeze({ valid: false, reason: 'constraint-unavailable' });
    return verdict(compareValidation(candidate, first, second, rule.operator ?? 'between'), 'constraint-failed');
}

/** Evaluates the standard scalar conditional-format families used by the grid. */
export function evaluateXlsxConditionalFormatting(rule: Condition, value: Scalar, context: Context = {}) {
    if (!rule || typeof rule !== 'object')
        throw new TypeError('XLSX conditional-format rule must be an object');
    const values = context.values ?? [];
    if (rule.type === 'duplicateValues')
        return values.filter((candidate) => equal(candidate, value)).length > 1;
    if (rule.type === 'uniqueValues')
        return values.filter((candidate) => equal(candidate, value)).length === 1;
    if (rule.type === 'containsBlanks')
        return value === null || value === undefined || value === '';
    if (rule.type === 'notContainsBlanks')
        return value !== null && value !== undefined && value !== '';
    if (rule.type === 'containsErrors')
        return isSpreadsheetError(value);
    if (rule.type === 'notContainsErrors')
        return !isSpreadsheetError(value);
    if (rule.type === 'containsText')
        return String(value).toLocaleLowerCase('und').includes(String(rule.text ?? '').toLocaleLowerCase('und'));
    if (rule.type === 'notContainsText')
        return !String(value).toLocaleLowerCase('und').includes(String(rule.text ?? '').toLocaleLowerCase('und'));
    if (rule.type === 'beginsWith')
        return String(value).toLocaleLowerCase('und').startsWith(String(rule.text ?? '').toLocaleLowerCase('und'));
    if (rule.type === 'endsWith')
        return String(value).toLocaleLowerCase('und').endsWith(String(rule.text ?? '').toLocaleLowerCase('und'));
    if (rule.type === 'cellIs') {
        const first = formulaScalar(rule.formulas?.[0], context);
        const second = formulaScalar(rule.formulas?.[1], context);
        const candidate = value;
        return numeric(candidate) && Number.isFinite(first)
            && compareValidation(candidate, first, second, rule.operator ?? 'equal');
    }
    if (rule.type === 'expression') {
        const result = context.evaluateFormula?.(rule.formulas?.[0] ?? '', value);
        return result === true || typeof result === 'number' && result !== 0;
    }
    if (rule.type === 'aboveAverage')
        return evaluateAverageRule(rule, value, values);
    if (rule.type === 'timePeriod')
        return evaluateTimePeriod(rule.timePeriod, value, context);
    if (rule.type === 'top10') {
        // CT_CfRule defaults rank to zero. An absent rank does not select
        // ten cells implicitly. Only numeric cells participate in ranking.
        const rank = rule.rank ?? 0;
        if (!rank || !numeric(value)) return false;
        const numbers = values.filter(numeric).sort((left: number, right: number) => left - right);
        if (!numbers.length) return false;
        const count = Math.min(numbers.length, rule.percent ? Math.ceil(numbers.length * rank / 100) : rank);
        return rule.bottom ? value <= itemAt(numbers, count - 1) : value >= itemAt(numbers, numbers.length - count);
    }
    return false;
}

function evaluateAverageRule(rule: Condition, value: Scalar, values:readonly Scalar[]) {
    const numbers = values.filter(numeric);
    const candidate = value;
    if (numbers.length === 0 || !numeric(candidate))
        return false;
    const average = numbers.reduce((total, item) => total + item, 0) / numbers.length;
    const variance = numbers.reduce((total, item: number) => total + ((item - average) ** 2), 0) / numbers.length;
    const deviation = Math.sqrt(variance) * (rule.stdDev ?? 0);
    const threshold = rule.aboveAverage === false ? average - deviation : average + deviation;
    return rule.aboveAverage === false
        ? (rule.equalAverage ? candidate <= threshold : candidate < threshold)
        : (rule.equalAverage ? candidate >= threshold : candidate > threshold);
}

function evaluateTimePeriod(period: string|undefined, value: Scalar, context: Context) {
    const candidate = Number(value);
    const today = Number(context.todaySerial);
    if (!Number.isFinite(candidate) || !Number.isFinite(today))
        return false;
    const day = Math.floor(candidate);
    const todayDay = Math.floor(today);
    if (period === 'today') return day === todayDay;
    if (period === 'yesterday') return day === todayDay - 1;
    if (period === 'tomorrow') return day === todayDay + 1;
    if (period === 'last7Days') return day >= todayDay - 6 && day <= todayDay;
    const dateSystem = context.dateSystem ?? '1900';
    const candidateDate = serialCalendarDate(day, dateSystem);
    const todayDate = serialCalendarDate(todayDay, dateSystem);
    if (!candidateDate || !todayDate)
        return false;
    if (period === 'thisMonth') return sameMonth(candidateDate, todayDate, 0);
    if (period === 'lastMonth') return sameMonth(candidateDate, todayDate, -1);
    if (period === 'nextMonth') return sameMonth(candidateDate, todayDate, 1);
    const weekStart = startOfWeek(todayDate, context.weekStartsOn ?? 1);
    const candidateTime = Date.UTC(candidateDate.year, candidateDate.month - 1, candidateDate.day);
    const offset = period === 'lastWeek' ? -7 : period === 'nextWeek' ? 7 : period === 'thisWeek' ? 0 : undefined;
    return offset !== undefined
        && candidateTime >= weekStart + offset * 86_400_000
        && candidateTime < weekStart + (offset + 7) * 86_400_000;
}

function serialCalendarDate(serial: number, dateSystem: XlsxDateSystem) {
    const value = xlsxSerialToDateTime(serial, dateSystem);
    if (!value || value.kind === 'timeOnly')
        return undefined;
    return value;
}

function sameMonth(candidate:DatePoint, today:DatePoint, offset: number) {
    const target = new Date(Date.UTC(today.year, today.month - 1 + offset, 1));
    return candidate.year === target.getUTCFullYear() && candidate.month === target.getUTCMonth() + 1;
}

function startOfWeek(date:DatePoint, weekStartsOn: number) {
    if (!Number.isSafeInteger(weekStartsOn) || weekStartsOn < 0 || weekStartsOn > 6)
        throw new RangeError(`XLSX conditional-format weekStartsOn is outside 0:6: ${weekStartsOn}`);
    const time = Date.UTC(date.year, date.month - 1, date.day);
    const weekday = new Date(time).getUTCDay();
    return time - ((weekday - weekStartsOn + 7) % 7) * 86_400_000;
}

function isSpreadsheetError(value:Scalar) {
    if (value && typeof value === 'object' && 'kind' in value && value.kind === 'error')
        return true;
    return typeof value === 'string' && /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|CONNECT!)$/iu.test(value);
}

export function validationList(rule: Pick<Rule,'listText'|'formula1'>, context: Context) {
    const source = rule.listText ?? rule.formula1;
    if (typeof source !== 'string')
        return undefined;
    if (rule.listText!==undefined&&source.includes('"'))return xlsxQuotedItems(source);
    if (source.startsWith('"') && source.endsWith('"'))
        return source.slice(1, -1).replaceAll('""', '"').split(',');
    return typeof context.resolveList === 'function' ? context.resolveList(source) : undefined;
}
function formulaScalar(source: string|undefined, context: Context) {
    if (source === undefined)
        return undefined;
    const direct = Number(source);
    if (String(source).trim() !== '' && Number.isFinite(direct))
        return direct;
    const result = typeof context.evaluateFormula === 'function' ? Number(context.evaluateFormula(source)) : NaN;
    return Number.isFinite(result) ? result : undefined;
}
function compareValidation(value: number, first: number | undefined, second: number | undefined, operator: string) {
    if (first===undefined) return operator==='notEqual';
    if (operator === 'between') return second!==undefined && value >= first && value <= second;
    if (operator === 'notBetween') return value < first || second!==undefined && value > second;
    if (operator === 'equal') return value === first;
    if (operator === 'notEqual') return value !== first;
    if (operator === 'lessThan') return value < first;
    if (operator === 'lessThanOrEqual') return value <= first;
    if (operator === 'greaterThan') return value > first;
    if (operator === 'greaterThanOrEqual') return value >= first;
    return false;
}
function verdict(valid: boolean, reason: string): Verdict {
    return Object.freeze(valid ? { valid: true } : { valid: false, reason });
}
function equal(left: Scalar,right: Scalar) {
    return String(left).toLocaleLowerCase('und') === String(right).toLocaleLowerCase('und');
}

export function rangeContains(reference: string, cell: XlsxCellReference) {
    const range = parseXlsxCellRangeReference(reference);
    return cell.row >= range.start.row && cell.row <= range.end.row
        && cell.column >= range.start.column && cell.column <= range.end.column;
}

function cellAddress({ row, column }: XlsxCellReference) {
    let value = column;
    let label = '';
    while (value > 0) {
        label = String.fromCharCode(65 + (value - 1) % 26) + label;
        value = Math.floor((value - 1) / 26);
    }
    return `${label}${row}`;
}
