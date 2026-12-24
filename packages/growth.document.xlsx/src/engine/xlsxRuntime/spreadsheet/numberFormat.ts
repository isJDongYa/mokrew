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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { XlsxDateSystem } from './spreadsheetTypes.js';
import { xlsxSerialToDateTime, xlsxSerialToDuration } from './dateSerial.js';

type FormatOptions = { locale?: string; dateSystem?: XlsxDateSystem };
type Separators = { group: string; decimal: string; first: number; repeat: number };
type Section = ReturnType<typeof parseNumberFormatSection>;
type TimeField = { symbol: string; width: number };
type FormatToken = { raw: string } & (
    | {kind: 'literal' | 'spacing' | 'fill' | 'modifier'; value: string; escaped?: boolean; quoted?: boolean}
    | {kind: 'condition'; operator: string; value: number}
    | {kind: 'color'; name: string}
    | {kind: 'locale'; currency: string; localeId?: string}
    | ({kind: 'dateTime'} & TimeField)
    | ({kind: 'elapsedTime'} & TimeField)
    | {kind: 'placeholder'; required: number; optional: number; spaced: number}
    | {kind: 'exponent'; sign: string; digits: number}
    | {kind: 'amPm' | 'text' | 'decimal' | 'comma' | 'percent' | 'fraction'}
);

export const XLSX_BUILTIN_NUMBER_FORMATS = Object.freeze(new Map([
    [0, 'General'], [1, '0'], [2, '0.00'], [3, '#,##0'], [4, '#,##0.00'],
    [9, '0%'], [10, '0.00%'], [11, '0.00E+00'], [12, '# ?/?'], [13, '# ??/??'],
    [14, 'mm-dd-yy'], [15, 'd-mmm-yy'], [16, 'd-mmm'], [17, 'mmm-yy'],
    [18, 'h:mm AM/PM'], [19, 'h:mm:ss AM/PM'], [20, 'h:mm'], [21, 'h:mm:ss'],
    [22, 'm/d/yy h:mm'], [37, '#,##0 ;(#,##0)'], [38, '#,##0 ;[Red](#,##0)'],
    [39, '#,##0.00;(#,##0.00)'], [40, '#,##0.00;[Red](#,##0.00)'],
    [45, 'mm:ss'], [46, '[h]:mm:ss'], [47, 'mmss.0'], [48, '##0.0E+0'], [49, '@'],
]));

export function xlsxNumberFormatCode(numberFormatId: number, customFormats: ReadonlyMap<number, string> | undefined) {
    return customFormats?.get(numberFormatId) ?? XLSX_BUILTIN_NUMBER_FORMATS.get(numberFormatId) ?? 'General';
}

export function parseXlsxNumberFormat(formatCode: string) {
    if (typeof formatCode !== 'string')
        throw new TypeError('XLSX number format code must be a string');
    if (formatCode.length > 255)
        throw new RangeError('XLSX number format code cannot exceed 255 characters');
    const sources = splitNumberFormatSections(formatCode);
    if (sources.length > 4)
        throw new Error(`XLSX number format cannot contain more than four sections: ${sources.length}`);
    const sections = sources.map((source, index) => parseNumberFormatSection(source, index));
    return Object.freeze({
        kind: 'numberFormat',
        source: formatCode,
        sections: Object.freeze(sections),
    });
}

export function serializeXlsxNumberFormat(format: ReturnType<typeof parseXlsxNumberFormat>) {
    if (!format || format.kind !== 'numberFormat' || !isList(format.sections)
        || format.sections.length === 0 || format.sections.length > 4) {
        throw new TypeError('XLSX number format AST must contain one through four sections');
    }
    const code = format.sections.map((section, sectionIndex) => {
        if (!section || !isList(section.tokens))
            throw new TypeError(`XLSX number format section ${sectionIndex} must contain tokens`);
        return section.tokens.map((token: {raw:string}, tokenIndex: number) => {
            if (!token || typeof token.raw !== 'string')
                throw new TypeError(`XLSX number format token ${sectionIndex}:${tokenIndex} must retain raw text`);
            return token.raw;
        }).join('');
    }).join(';');
    if (code.length > 255)
        throw new RangeError('Serialized XLSX number format code cannot exceed 255 characters');
    return code;
}

export function formatXlsxNumber(value: number, formatCode = 'General', options: FormatOptions = {}) {
    return evaluateXlsxNumberFormat(value, formatCode, options).text;
}

// A short m following hours or preceding seconds is a minute, even when
// quoted labels or escaped separators intervene between the fields.
function minuteField(fields: readonly TimeField[], index: number) {
    return itemAt(fields, index).width <= 2 && (fields[index - 1]?.symbol === 'h' || fields[index + 1]?.symbol === 's');
}

export function xlsxTemporalFormatKind(formatCode: string | ReturnType<typeof parseXlsxNumberFormat>, sectionIndex: number) {
    const model = typeof formatCode === 'string' ? parseXlsxNumberFormat(formatCode) : formatCode;
    const tokens = model.sections[sectionIndex]?.tokens ?? [];
    if (tokens.some(token => token.kind === 'elapsedTime')) return 'elapsed';
    const fields = tokens.filter(token => token.kind === 'dateTime');
    if (fields.some(({symbol}, index: number) => symbol === 'd' || symbol === 'y'
        || symbol === 'm' && !minuteField(fields, index))) return 'calendar';
    return 'time';
}

export function evaluateXlsxNumberFormat(value: unknown, formatCode: string | ReturnType<typeof parseXlsxNumberFormat> = 'General', options: FormatOptions = {}) {
    const format = typeof formatCode === 'string' ? parseXlsxNumberFormat(formatCode) : formatCode;
    if (!format || format.kind !== 'numberFormat' || !isList(format.sections))
        throw new TypeError('XLSX number format evaluation requires a format string or AST');
    const { sections } = format;
    const last = sections.at(-1);
    const textIndex = last?.kind === 'text' ? last.index : 3;
    if (typeof value === 'string') {
        const model = sections[textIndex];
        return formatEvaluation(model ? formatTextSection(value, model.tokens) : value, textIndex, model ?? { kind: 'text' });
    }
    if (typeof value !== 'number' || !Number.isFinite(value))
        return formatEvaluation(String(value ?? ''), 0, sections[0] ?? { kind: 'literal' });

    const { section, absolute } = selectSection(value, sections, textIndex);
    const number = absolute ? Math.abs(value) : value;
    const separators = numberSeparators(options.locale);
    let text: string;
    if (!section || section.kind === 'general')
        text = generalNumber(number, separators);
    else if (section.kind === 'dateTime')
        text = formatDateTime(number, section, options.dateSystem ?? '1900', separators);
    else if (section.kind === 'literal')
        text = section.tokens.map(tokenText).join('');
    else
        text = formatNumericSection(number, section, separators);
    return formatEvaluation(text, section?.index ?? 0, section ?? { kind: 'general' });
}

function splitNumberFormatSections(code: string) {
    const sections: string[] = [];
    let current = '';
    let quoted = false;
    let bracketDepth = 0;
    for (let index = 0; index < code.length; index += 1) {
        const character = code[index];
        if (!quoted && (character === '\\' || character === '_' || character === '*')) {
            if (index + 1 >= code.length) {
                const label = character === '\\' ? 'escape' : character === '_' ? 'spacing directive' : 'fill directive';
                throw new Error(`XLSX number format has a dangling ${label}`);
            }
            current += character + code[index + 1];
            index += 1;
            continue;
        }
        if (character === '"')
            quoted = !quoted;
        else if (!quoted && character === '[')
            bracketDepth += 1;
        else if (!quoted && character === ']') {
            if (bracketDepth === 0)
                throw new Error('XLSX number format contains an unmatched closing bracket');
            bracketDepth -= 1;
        }
        if (!quoted && bracketDepth === 0 && character === ';') {
            sections.push(current);
            current = '';
        }
        else {
            current += character;
        }
    }
    if (quoted)
        throw new Error('XLSX number format contains an unterminated quote');
    if (bracketDepth !== 0)
        throw new Error('XLSX number format contains an unterminated bracket');
    sections.push(current);
    return sections;
}

function parseNumberFormatSection(source: string, index: number) {
    const tokens: FormatToken[] = [];
    let condition: Readonly<{ operator: string; value: number; }> | undefined;
    let color: string | undefined;
    let locale: Readonly<{ currency: string; localeId: string | undefined; }> | undefined;
    for (let offset = 0; offset < source.length;) {
        const character = source.charAt(offset);
        if (character === '"') {
            const end = source.indexOf('"', offset + 1);
            if (end < 0)
                throw new Error(`XLSX number format section ${index + 1} contains an unterminated quote`);
            tokens.push(token('literal', source.slice(offset, end + 1), { value: source.slice(offset + 1, end), quoted: true }));
            offset = end + 1;
            continue;
        }
        if (character === '\\' || character === '_' || character === '*') {
            if (offset + 1 >= source.length) {
                const label = character === '\\' ? 'escape' : character === '_' ? 'spacing directive' : 'fill directive';
                throw new Error(`XLSX number format section ${index + 1} contains a dangling ${label}`);
            }
            const raw = source.slice(offset, offset + 2);
            const kind = character === '\\' ? 'literal' : character === '_' ? 'spacing' : 'fill';
            tokens.push(token(kind, raw, { value: source.charAt(offset + 1), ...(character === '\\' ? { escaped: true } : {}) }));
            offset += 2;
            continue;
        }
        if (character === '[') {
            const end = source.indexOf(']', offset + 1);
            if (end < 0)
                throw new Error(`XLSX number format section ${index + 1} contains an unterminated bracket`);
            const raw = source.slice(offset, end + 1);
            const content = source.slice(offset + 1, end);
            const parsed = bracketToken(raw, content);
            tokens.push(parsed);
            if (parsed.kind === 'condition') {
                if (condition)
                    throw new Error(`XLSX number format section ${index + 1} contains duplicate conditions`);
                condition = Object.freeze({ operator: parsed.operator, value: parsed.value });
            }
            else if (parsed.kind === 'color') {
                if (color)
                    throw new Error(`XLSX number format section ${index + 1} contains duplicate colors`);
                color = parsed.name;
            }
            else if (parsed.kind === 'locale') {
                if (locale)
                    throw new Error(`XLSX number format section ${index + 1} contains duplicate locale declarations`);
                locale = Object.freeze({ currency: parsed.currency, localeId: 'localeId' in parsed && typeof parsed.localeId === 'string' ? parsed.localeId : undefined });
            }
            offset = end + 1;
            continue;
        }
        const remaining = source.slice(offset);
        const amPm = /^(?:AM\/PM|A\/P)/iu.exec(remaining)?.[0];
        if (amPm) {
            tokens.push(token('amPm', amPm));
            offset += amPm.length;
            continue;
        }
        const exponent = /^E[+-]?0+/iu.exec(remaining)?.[0];
        if (exponent) {
            tokens.push(token('exponent', exponent, { sign: exponent.includes('+') ? '+' : exponent.includes('-') ? '-' : '', digits: (exponent.match(/0/gu) ?? []).length }));
            offset += exponent.length;
            continue;
        }
        const dateTime = /^(?:yyyy|yyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s)/iu.exec(remaining)?.[0];
        if (dateTime) {
            tokens.push(token('dateTime', dateTime, { symbol: dateTime.charAt(0).toLowerCase(), width: dateTime.length }));
            offset += dateTime.length;
            continue;
        }
        const placeholders = /^[0#?]+/u.exec(remaining)?.[0];
        if (placeholders) {
            tokens.push(token('placeholder', placeholders, {
                required: [...placeholders].filter((value) => value === '0').length,
                optional: [...placeholders].filter((value) => value === '#').length,
                spaced: [...placeholders].filter((value) => value === '?').length,
            }));
            offset += placeholders.length;
            continue;
        }
        const simpleKind = ({ '@': 'text', '.': 'decimal', ',': 'comma', '%': 'percent', '/': 'fraction' } as const)[character];
        if (simpleKind) {
            tokens.push(token(simpleKind, character));
            offset += 1;
            continue;
        }
        let end = offset + 1;
        while (end < source.length && !'["\\_*@.%,/0#?]'.includes(source.charAt(end))
            && !/^(?:AM\/PM|A\/P|E[+-]?0+|yyyy|yyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s)/iu.test(source.slice(end))) {
            end += 1;
        }
        tokens.push(token('literal', source.slice(offset, end), { value: source.slice(offset, end) }));
        offset = end;
    }
    return Object.freeze({
        index,
        source,
        kind: numberFormatSectionKind(source, tokens),
        tokens: Object.freeze(tokens),
        ...(condition ? { condition } : {}),
        ...(color ? { color } : {}),
        ...(locale ? { locale } : {}),
    });
}

function bracketToken(raw: string, content: string) {
    const conditional = /^(<=|>=|<>|=|<|>)(-?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)$/iu.exec(content);
    if (conditional?.[1])
        return token('condition', raw, { operator: conditional[1], value: Number(conditional[2]) });
    if (/^(?:black|blue|cyan|green|magenta|red|white|yellow|color *\d+)$/iu.test(content))
        return token('color', raw, { name: content });
    if (/^[hms]+$/iu.test(content))
        return token('elapsedTime', raw, { symbol: content.charAt(0).toLowerCase(), width: content.length });
    if (content.startsWith('$')) {
        // [MS-XLSX] §2.5.4 uses a full culture tag in place of LCID.
        // The last component of "de-DE" also looks like a hex number.
        const tagged = /^\$(.*?)-((?:[a-z]{2,8}|[ix])(?:-[a-z0-9]{1,8})*(?:,[0-9a-f]{1,4})?)$/iu.exec(content);
        if (tagged?.[2] && tagged[1]!==undefined && !/^[0-9a-f]{3,}$/iu.test(tagged[2]))
            return token('locale', raw, { currency: tagged[1], ...optionalField('localeId', tagged[2]) });
        const separator = content.lastIndexOf('-');
        if (separator < 0 && content.length > 1)
            return token('locale', raw, { currency: content.slice(1) });
        if (separator > 0 && /^[0-9A-F]+$/iu.test(content.slice(separator + 1))) {
            return token('locale', raw, {
                currency: content.slice(1, separator),
                localeId: content.slice(separator + 1).toUpperCase(),
            });
        }
    }
    return token('modifier', raw, { value: content });
}

function numberFormatSectionKind(source: string, tokens: readonly FormatToken[]) {
    if (/^\s*general\s*$/iu.test(source) || tokens.some(t => t.kind === 'literal' && /^general$/iu.test(t.raw)))
        return 'general';
    if (tokens.some(({ kind }) => kind === 'dateTime' || kind === 'elapsedTime' || kind === 'amPm'))
        return 'dateTime';
    if (tokens.some(({ kind }) => kind === 'exponent'))
        return 'scientific';
    if (tokens.some(({ kind }) => kind === 'fraction') && tokens.some(({ kind }) => kind === 'placeholder'))
        return 'fraction';
    if (tokens.some(({ kind }) => kind === 'text'))
        return 'text';
    if (tokens.some(({ kind }) => kind === 'placeholder' || kind === 'percent'))
        return 'number';
    return 'literal';
}

function token<K extends string, T extends object>(kind: K, raw: string, extra: T): Readonly<{kind: K; raw: string} & T>;
function token<K extends string>(kind: K, raw: string): Readonly<{kind: K; raw: string}>;
function token(kind: string, raw: string, extra?: object) {
    return Object.freeze({ kind, raw, ...extra });
}

// Use the parsed directives. A quoted "[Red]" or "[>0]" is display text.
function selectSection(value: number, sections: readonly Section[], count: number) {
    const numeric = sections.length > count ? sections.slice(0, count) : sections;
    if (numeric.some(section => section.condition)) {
        const matched = numeric.find(({condition}) => condition && matchesCondition(value, condition));
        return { section: matched ?? numeric.find(section => !section.condition), absolute: false };
    }
    const index = value < 0 && numeric.length > 1 ? 1 : value === 0 && numeric.length > 2 ? 2 : 0;
    return { section: numeric[index], absolute: index === 1 };
}

function matchesCondition(value: number, { operator, value: threshold }: NonNullable<Section['condition']>) {
    switch (operator) {
        case '<': return value < threshold;
        case '>': return value > threshold;
        case '<=': return value <= threshold;
        case '>=': return value >= threshold;
        case '=': return value === threshold;
        case '<>': return value !== threshold;
    }
    return undefined;
}

function tokenText(token: FormatToken) {
    switch (token.kind) {
        case 'literal': return token.value;
        case 'locale': return token.currency;
        case 'condition': case 'color': case 'modifier': case 'spacing': case 'fill': return '';
        default: return token.raw;
    }
}

function formatEvaluation(text: string, sectionIndex: number, section: Pick<Section, 'kind' | 'color' | 'locale'>) {
    return Object.freeze({
        text,
        sectionIndex,
        kind: section.kind,
        ...(section.color ? { color: section.color } : {}),
        ...(section.locale ? { locale: section.locale } : {}),
    });
}

function formatTextSection(value: string, tokens: readonly FormatToken[]) {
    return tokens.map(token => {
        if (token.kind === 'text') return value;
        if (token.kind === 'spacing') return ' ';
        return tokenText(token);
    }).join('');
}

// Separators follow the display region. The LCID stored in the format selects
// the calendar language and currency, and is independent of this setting.
const separatorCache = new Map<string | undefined, Separators>();
function numberSeparators(locale?: string) {
    const cached = separatorCache.get(locale);
    if (cached) return cached;
    const parts = new Intl.NumberFormat(locale, { numberingSystem: 'latn', useGrouping: 'always' })
        .formatToParts(123456789.5);
    const widths = parts.filter(part => part.type === 'integer').map(part => part.value.length);
    const separators = {
        group: parts.find(part => part.type === 'group')?.value ?? ',',
        decimal: parts.find(part => part.type === 'decimal')?.value ?? '.',
        first: widths.at(-1) ?? 3, repeat: widths.at(-2) ?? 3,
    };
    if (separatorCache.size >= 64) separatorCache.clear();
    separatorCache.set(locale, separators);
    return separators;
}

function formatNumericSection(number: number, section: Section, separators: Separators) {
    const { tokens } = section;
    const lastDigit = tokens.findLastIndex(token => token.kind === 'placeholder');
    let scale = 0;
    while (tokens[lastDigit + scale + 1]?.kind === 'comma') scale++;
    const power = 2 * tokens.filter(token => token.kind === 'percent').length - 3 * scale;
    const value = spreadsheetDisplayNumber(Math.abs(number) * 10 ** power);
    if (!Number.isFinite(value)) return generalNumber(number, separators);
    const sign = number < 0 ? '-' : '';
    if (section.kind === 'scientific')
        return sign + formatScientific(value, tokens, separators);
    if (section.kind === 'fraction') {
        const fraction = formatFraction(value, tokens);
        if (fraction !== undefined) return sign + fraction;
    }
    const decimal = formatDecimal(value, tokens, separators);
    return decimal ? sign + decimal : '';
}

// Round the already limited display digits in decimal. Number.toFixed can
// round a tie such as 1.005 down, and has a hard limit on the requested width.
function roundedDigits(value: number, places: number) {
    const [mantissa='', exponent] = value.toExponential().split('e');
    const digits = mantissa.replace('.', '');
    const keep = Number(exponent) + 1 + places;
    if (keep < 0) return '0';
    if (keep >= digits.length) return digits.padEnd(keep, '0');
    const head = digits.slice(0, keep) || '0';
    return digits.charAt(keep) < '5' ? head : String(BigInt(head) + 1n);
}

function formatDecimal(value: number, tokens: readonly FormatToken[], separators: Separators) {
    const point = tokens.findIndex(token => token.kind === 'decimal');
    const whole = point < 0 ? tokens : tokens.slice(0, point);
    const places = point < 0 ? 0 : tokens.slice(point + 1).reduce((n, t) => n + (t.kind === 'placeholder' ? t.raw.length : 0), 0);
    const digits = roundedDigits(value, places).padStart(places + 1, '0');
    const fraction = digits.slice(digits.length - places).replace(/0+$/u, '');
    const integer = digits.slice(0, digits.length - places).replace(/^0$/u, '');
    const lastWhole = whole.findLastIndex(t => t.kind === 'placeholder');
    const grouped = whole.some((t, i: number) => t.kind === 'comma' && i < lastWhole);
    const parts = tokens.map(t => t.kind === 'comma' ? '' : tokenText(t));
    let cursor = integer.length;
    let written = 0;
    function integerDigit(placeholder?: string) {
        const digit = cursor > 0 ? integer[--cursor] : placeholder === '0' ? '0' : undefined;
        if (!digit) return placeholder === '?' ? ' ' : '';
        const gap = written - separators.first;
        written++;
        return grouped && gap >= 0 && gap % separators.repeat === 0 ? digit + separators.group : digit;
    }
    let first = -1;
    for (let i = lastWhole; i >= 0; i--) {
        if (tokens[i]?.kind !== 'placeholder') continue;
        first = i;
        parts[i] = [...itemAt(tokens, i).raw].reverse().map(integerDigit).reverse().join('');
    }
    const overflow: string[] = [];
    while (cursor > 0) overflow.push(integerDigit());
    if (first >= 0) parts[first] = overflow.reverse().join('') + parts[first];
    if (point >= 0) {
        let offset = 0;
        let decimal = places === 0;
        for (let i = point + 1; i < tokens.length; i++) {
            if (tokens[i]?.kind !== 'placeholder') continue;
            parts[i] = [...itemAt(tokens, i).raw].map(symbol =>
                fraction[offset++] ?? (symbol === '0' ? '0' : symbol === '?' ? ' ' : '')).join('');
            decimal ||= itemAt(parts, i).length > 0;
        }
        parts[point] = (first < 0 ? overflow.reverse().join('') : '') + (decimal ? separators.decimal : '');
    }
    return parts.join('');
}

function formatScientific(value: number, tokens: readonly FormatToken[], separators: Separators) {
    const index = tokens.findIndex(t => t.kind === 'exponent');
    const exponent = tokens[index];
    if (exponent?.kind !== 'exponent') throw new TypeError('Missing scientific exponent');
    const mantissa = tokens.slice(0, index);
    const point = mantissa.findIndex(t => t.kind === 'decimal');
    const width = Math.max(1, mantissa.reduce((n, t, i: number) =>
        n + (t.kind === 'placeholder' && (point < 0 || i < point) ? t.raw.length : 0), 0));
    const places = mantissa.reduce((n, t, i: number) =>
        n + (t.kind === 'placeholder' && point >= 0 && i > point ? t.raw.length : 0), 0);
    const [significand, order] = value.toExponential().split('e');
    let power = Math.floor(Number(order) / width) * width;
    let coefficient = Number(significand + 'e' + (Number(order) - power));
    if (roundedDigits(coefficient, places).length > width + places) {
        coefficient = 1;
        power += width;
    }
    const sign = power < 0 ? '-' : exponent.sign === '+' ? '+' : '';
    return formatDecimal(coefficient, mantissa, separators) + exponent.raw[0] + sign
        + String(Math.abs(power)).padStart(exponent.digits, '0') + tokens.slice(index + 1).map(tokenText).join('');
}

function formatFraction(value: number, tokens: readonly FormatToken[]) {
    const slash = tokens.findIndex(t => t.kind === 'fraction');
    const numeratorToken = tokens[slash - 1];
    if (numeratorToken?.kind !== 'placeholder') return;
    const gap = tokens[slash - 2], integer = tokens[slash - 3];
    const mixed = gap?.kind === 'literal' && /^\s+$/u.test(gap.value)
        && integer?.kind === 'placeholder';
    const prefix = tokens.slice(0, slash - (mixed ? 3 : 1)).map(tokenText).join('');
    const tail = tokens.slice(slash + 1);
    const fixed = /^([1-9]\d*)/u.exec(tail.map(t => t.raw).join(''))?.[0];
    const denominatorToken = tail[0]?.kind === 'placeholder' ? tail[0] : undefined;
    if (!fixed && !denominatorToken) return;
    const denominatorSize = denominatorToken ? Math.min(1_000_000, 10 ** denominatorToken.raw.length - 1) : Number(fixed);
    if (!Number.isSafeInteger(denominatorSize)) return;
    const suffix = fixed ? tail.map(tokenText).join('').slice(fixed.length) : tail.slice(1).map(tokenText).join('');
    let whole = mixed ? Math.floor(value) : 0;
    let [numerator, denominator] = fixed
        ? [Math.round((value - whole) * denominatorSize), denominatorSize]
        : closestFraction(value - whole, denominatorSize);
    if (mixed && numerator === denominator) {
        whole++;
        numerator = 0;
    }
    const showWhole = mixed && (whole > 0 || integer.required);
    if (!numerator && mixed && !numeratorToken.required) return prefix + whole + suffix;
    const top = String(numerator).padStart(numeratorToken.required, '0').padStart(numeratorToken.raw.replaceAll('#', '').length, ' ');
    const bottom = denominatorToken ? String(denominator).padStart(denominatorToken.required, '0').padEnd(denominatorToken.raw.replaceAll('#', '').length, ' ') : fixed;
    return prefix + (showWhole ? whole + gap.value : '') + top + '/' + bottom + suffix;
}

// Adjacent convergents bound the best approximation. Stop before the next
// denominator exceeds the mask and compare the final bounded alternative.
function closestFraction(value: number, maximum: number) {
    let a = 0, b = 1, c = 1, d = 0;
    let remainder = value;
    while (true) {
        const digit = Math.floor(remainder);
        if (b + digit * d > maximum) break;
        [a, b, c, d] = [c, d, a + digit * c, b + digit * d];
        if (Math.abs(value - c / d) <= Number.EPSILON) return [c, d];
        remainder = 1 / (remainder - digit);
    }
    const steps = Math.floor((maximum - b) / d);
    const top = a + steps * c, bottom = b + steps * d;
    return Math.abs(value - top / bottom) < Math.abs(value - c / d) ? [top, bottom] : [c, d];
}

function formatDateTime(serial: number, section: Section, dateSystem: XlsxDateSystem, separators: Separators) {
    const { tokens } = section;
    const fields = tokens.filter(t => t.kind === 'dateTime' || t.kind === 'elapsedTime');
    const elapsed = fields.some(t => t.kind === 'elapsedTime');
    const usesAmPm = tokens.some(t => t.kind === 'amPm');
    const seconds = tokens.findIndex(t => 'symbol' in t && t.symbol === 's');
    const fractional = tokens[seconds + 2];
    const decimals = seconds >= 0 && tokens[seconds + 1]?.kind === 'decimal'
        && fractional?.kind === 'placeholder' ? fractional.required : 0;
    const locale = xlsxNumberFormatLocale(section.locale?.localeId);
    const parts = displayedTime(serial, dateSystem, elapsed, seconds >= 0 ? decimals : undefined);
    let output = elapsed && serial < 0 ? '-' : '';
    let field = 0;
    for (let i = 0; i < tokens.length; i++) {
        const token = itemAt(tokens, i);
        if (token.kind === 'elapsedTime') {
            const hours = BigInt('days' in parts ? (parts.days ?? 0) : 0) * 24n + BigInt(parts.hour);
            const minutes = hours * 60n + BigInt(parts.minute);
            const count = token.symbol === 'h' ? hours : token.symbol === 'm' ? minutes : minutes * 60n + BigInt(parts.second);
            output += String(count).padStart(token.width, '0');
            field++;
        } else if (token.kind === 'dateTime') {
            output += dateTokenValue(token.raw, parts, minuteField(fields, field), usesAmPm, locale);
            field++;
        } else if (token.kind === 'amPm') {
            output += token.raw.split('/')[parts.hour >= 12 ? 1 : 0];
        } else if (decimals && i === seconds + 1) {
            output += separators.decimal + String(parts.nanosecond).padStart(9, '0').slice(0, decimals).padEnd(decimals, '0');
            i++;
        } else {
            output += tokenText(token);
        }
    }
    return output;
}

function displayedTime(serial: number, dateSystem: XlsxDateSystem, elapsed: boolean, precision?: number) {
    let value: ReturnType<typeof xlsxSerialToDateTime> & {year?:number;month?:number;day?:number} | {days:number;hour:number;minute:number;second:number;nanosecond:number};
    if (elapsed) {
        const { days, hours, minutes, seconds, nanoseconds } = xlsxSerialToDuration(serial);
        value = { days, hour: hours, minute: minutes, second: seconds, nanosecond: nanoseconds };
    } else {
        value = xlsxSerialToDateTime(serial, dateSystem);
        if (value.kind === 'timeOnly') value = { ...value, year: 1900, month: 1, day: 0 };
    }
    if (precision === undefined) return value;
    const quantum = 10 ** Math.max(0, 9 - precision);
    const nanosecond = Math.round(value.nanosecond / quantum) * quantum;
    if (nanosecond < 1_000_000_000) return { ...value, nanosecond };
    const whole = value.hour * 3600 + value.minute * 60 + value.second + 1;
    if (whole === 86_400) {
        if (!('days' in value)) return xlsxSerialToDateTime(Math.floor(serial) + 1, dateSystem);
        return { days: value.days + 1, hour: 0, minute: 0, second: 0, nanosecond: 0 };
    }
    return { ...value, hour: Math.floor(whole / 3600), minute: Math.floor(whole / 60) % 60,
        second: whole % 60, nanosecond: 0 };
}

function dateTokenValue(token: string, parts: ReturnType<typeof displayedTime>, minutes: boolean, usesAmPm: boolean, locale: string | undefined) {
    const lower = token.toLowerCase();
    const { year, month, day } = 'year' in parts ? parts : { year: 1900, month: 1, day: 0 };
    if (lower.startsWith('y'))
        return lower.length <= 2 ? String(year % 100).padStart(2, '0') : String(year).padStart(4, '0');
    if (lower.startsWith('d')) {
        if (lower.length === 1)
            return String(day);
        if (lower.length === 2)
            return String(day).padStart(2, '0');
        const date = new Date(0);
        date.setUTCFullYear(year, month - 1, Math.max(1, day));
        if (locale) return localizedDateName(locale, 'weekday', lower.length === 3 ? 'short' : 'long', date);
        return lower.length === 3 ? WEEKDAYS_SHORT[date.getUTCDay()] : WEEKDAYS_LONG[date.getUTCDay()];
    }
    if (lower.startsWith('h')) {
        const hour = usesAmPm ? (parts.hour % 12 || 12) : parts.hour;
        return lower.length === 2 ? String(hour).padStart(2, '0') : String(hour);
    }
    if (lower.startsWith('s'))
        return lower.length === 2 ? String(parts.second).padStart(2, '0') : String(parts.second);
    const number = minutes ? parts.minute : month;
    if (!minutes && lower.length >= 3) {
        if (locale) return localizedDateName(locale, 'month', lower.length === 3 ? 'short' : lower.length === 4 ? 'long' : 'narrow',
            new Date(Date.UTC(2000, number - 1, 1)));
        return lower.length === 3 ? MONTHS_SHORT[number - 1] : lower.length === 4 ? MONTHS_LONG[number - 1] : itemAt(MONTHS_LONG, number - 1)[0];
    }
    return lower.length === 2 ? String(number).padStart(2, '0') : String(number);
}

function generalNumber(value: number, separators: Separators) {
    return spreadsheetDisplayNumber(value).toString().replace('.', separators.decimal);
}

function spreadsheetDisplayNumber(value: number) {
    // Match the 15 significant digits of SpreadsheetML's reference applications in the
    // visible decimal value. The parsed number and its serialized lexical stay intact.
    const rounded = Number(value.toPrecision(15));
    return Number.isFinite(rounded) ? rounded : value;
}

const MONTHS_SHORT = Object.freeze(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']);
const MONTHS_LONG = Object.freeze(['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']);
const WEEKDAYS_SHORT = Object.freeze(['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']);
const WEEKDAYS_LONG = Object.freeze(['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']);

// Windows language identifiers used by authored [$-LCID] number formats.
export function xlsxNumberFormatLocale(localeId: string | undefined) {
    if (!localeId) return;
    if (/^[0-9a-f]+$/iu.test(localeId)) {
        const legacy = FORMAT_LOCALES.get(Number.parseInt(localeId, 16) & 0xffff);
        if (legacy || localeId.length !== 2) return legacy;
    }
    // Preserve the optional calendar/numeral mask and private tags in the
    // format AST without passing them as unsupported Intl locale names.
    const language = itemAt(localeId.split(','), 0);
    if (/^x-/iu.test(language)) return;
    try { return Intl.getCanonicalLocales(language)[0]; } catch { return undefined; }
}
const FORMAT_LOCALES = new Map([
    [0x0401, 'ar-SA'], [0x0402, 'bg-BG'], [0x0404, 'zh-TW'], [0x0405, 'cs-CZ'],
    [0x0406, 'da-DK'], [0x0407, 'de-DE'], [0x0408, 'el-GR'], [0x0409, 'en-US'],
    [0x040b, 'fi-FI'], [0x040c, 'fr-FR'], [0x040d, 'he-IL'], [0x040e, 'hu-HU'],
    [0x040f, 'is-IS'], [0x0410, 'it-IT'], [0x0411, 'ja-JP'], [0x0412, 'ko-KR'],
    [0x0413, 'nl-NL'], [0x0414, 'nb-NO'], [0x0415, 'pl-PL'], [0x0416, 'pt-BR'],
    [0x0418, 'ro-RO'], [0x0419, 'ru-RU'], [0x041a, 'hr-HR'], [0x041b, 'sk-SK'],
    [0x041d, 'sv-SE'], [0x041e, 'th-TH'], [0x041f, 'tr-TR'], [0x0421, 'id-ID'],
    [0x0422, 'uk-UA'], [0x0424, 'sl-SI'], [0x0425, 'et-EE'], [0x0426, 'lv-LV'],
    [0x0427, 'lt-LT'], [0x042a, 'vi-VN'], [0x0439, 'hi-IN'], [0x0804, 'zh-CN'],
    [0x0807, 'de-CH'], [0x0809, 'en-GB'], [0x080a, 'es-MX'], [0x080c, 'fr-BE'],
    [0x0810, 'it-CH'], [0x0816, 'pt-PT'], [0x0c04, 'zh-HK'], [0x0c09, 'en-AU'],
    [0x0c0a, 'es-ES'], [0x0c0c, 'fr-CA'], [0x1009, 'en-CA'], [0x100c, 'fr-CH'],
    [0x040a, 'es-ES'],
]);
const dateNameFormatters = new Map<string, Intl.DateTimeFormat>();

function localizedDateName(locale: string, field: string, width: 'short' | 'long' | 'narrow', date: Date) {
    const key = `${locale}:${field}:${width}`;
    let formatter = dateNameFormatters.get(key);
    if (!formatter) {
        formatter = new Intl.DateTimeFormat(locale, { [field]: width, calendar: 'gregory', timeZone: 'UTC' });
        dateNameFormatters.set(key, formatter);
    }
    return formatter.format(date);
}
