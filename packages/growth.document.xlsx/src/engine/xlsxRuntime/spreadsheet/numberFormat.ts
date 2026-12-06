// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/numberFormat.mjs
import { xlsxSerialToDateTime } from './dateSerial.js';

export const XLSX_BUILTIN_NUMBER_FORMATS = Object.freeze(new Map([
    [0, 'General'], [1, '0'], [2, '0.00'], [3, '#,##0'], [4, '#,##0.00'],
    [9, '0%'], [10, '0.00%'], [11, '0.00E+00'], [12, '# ?/?'], [13, '# ??/??'],
    [14, 'mm-dd-yy'], [15, 'd-mmm-yy'], [16, 'd-mmm'], [17, 'mmm-yy'],
    [18, 'h:mm AM/PM'], [19, 'h:mm:ss AM/PM'], [20, 'h:mm'], [21, 'h:mm:ss'],
    [22, 'm/d/yy h:mm'], [37, '#,##0 ;(#,##0)'], [38, '#,##0 ;[Red](#,##0)'],
    [39, '#,##0.00;(#,##0.00)'], [40, '#,##0.00;[Red](#,##0.00)'],
    [45, 'mm:ss'], [46, '[h]:mm:ss'], [47, 'mmss.0'], [48, '##0.0E+0'], [49, '@'],
]));

export function xlsxNumberFormatCode(numberFormatId, customFormats) {
    return customFormats?.get(numberFormatId) ?? XLSX_BUILTIN_NUMBER_FORMATS.get(numberFormatId) ?? 'General';
}

export function parseXlsxNumberFormat(formatCode) {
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

export function serializeXlsxNumberFormat(format) {
    if (!format || format.kind !== 'numberFormat' || !Array.isArray(format.sections)
        || format.sections.length === 0 || format.sections.length > 4) {
        throw new TypeError('XLSX number format AST must contain one through four sections');
    }
    const code = format.sections.map((section, sectionIndex) => {
        if (!section || !Array.isArray(section.tokens))
            throw new TypeError(`XLSX number format section ${sectionIndex} must contain tokens`);
        return section.tokens.map((token, tokenIndex) => {
            if (!token || typeof token.raw !== 'string')
                throw new TypeError(`XLSX number format token ${sectionIndex}:${tokenIndex} must retain raw text`);
            return token.raw;
        }).join('');
    }).join(';');
    if (code.length > 255)
        throw new RangeError('Serialized XLSX number format code cannot exceed 255 characters');
    return code;
}

export function formatXlsxNumber(value, formatCode = 'General', options = {}) {
    return evaluateXlsxNumberFormat(value, formatCode, options).text;
}

export function xlsxTemporalFormatKind(formatCode, sectionIndex) {
    const model = typeof formatCode === 'string' ? parseXlsxNumberFormat(formatCode) : formatCode;
    const tokens = model.sections[sectionIndex]?.tokens ?? [];
    if (tokens.some(token => token.kind === 'elapsedTime')) return 'elapsed';
    const fields = tokens.filter(token => token.kind === 'dateTime');
    if (fields.some(({symbol}, index) => symbol === 'd' || symbol === 'y'
        || symbol === 'm' && fields[index-1]?.symbol !== 'h' && fields[index+1]?.symbol !== 's')) return 'calendar';
    return 'time';
}

export function evaluateXlsxNumberFormat(value, formatCode = 'General', options = {}) {
    const format = typeof formatCode === 'string' ? parseXlsxNumberFormat(formatCode) : formatCode;
    if (!format || format.kind !== 'numberFormat' || !Array.isArray(format.sections))
        throw new TypeError('XLSX number format evaluation requires a format string or AST');
    const sections = format.sections.map(({ source }) => source);
    if (typeof value === 'string') {
        const sectionIndex = format.sections.length === 1 && format.sections[0].tokens.some(token => token.kind === 'text') ? 0 : 3;
        const model = format.sections[sectionIndex];
        return formatEvaluation(model ? formatTextSection(value, model.tokens) : value, sectionIndex, model ?? { kind: 'text' });
    }
    if (typeof value !== 'number' || !Number.isFinite(value))
        return formatEvaluation(String(value ?? ''), 0, format.sections[0] ?? { kind: 'literal' });
    const selection = selectSection(value, sections);
    const sectionModel = format.sections[selection.index] ?? format.sections[0] ?? { kind: 'literal' };
    const visibleSection = displaySection(selection.section);
    const scaledSection = removeScalingCommas(visibleSection);
    const section = stripMetadata(scaledSection.section);
    const number = selection.absolute ? Math.abs(value) : value;
    if (!section || /^general$/iu.test(section.trim()))
        return formatEvaluation(section ? generalNumber(number) : '', selection.index, sectionModel);
    if (isDateTimeFormat(section))
        return formatEvaluation(formatDateTime(number, section, options.dateSystem ?? '1900', sectionModel.locale?.localeId), selection.index, sectionModel);
    const percentCount = countUnescaped(section, '%');
    const scaled = number * (100 ** percentCount) / (1000 ** scaledSection.count);
    let text;
    if (/[0#?][^;]*E[+-]?0/iu.test(removeQuoted(section)))
        text = formatScientific(scaled, section);
    else if (/[#0?]+\s+[?0#]+\/(?:[?0#]+|\d+)/u.test(removeQuoted(section)))
        text = formatFraction(scaled, section);
    else
        text = formatDecimal(scaled, section);
    return formatEvaluation(text, selection.index, sectionModel);
}

function splitNumberFormatSections(code) {
    const sections = [];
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

function parseNumberFormatSection(source, index) {
    const tokens = [];
    let condition;
    let color;
    let locale;
    for (let offset = 0; offset < source.length;) {
        const character = source[offset];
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
            tokens.push(token(kind, raw, { value: source[offset + 1], ...(character === '\\' ? { escaped: true } : {}) }));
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
                locale = Object.freeze({ currency: parsed.currency, localeId: parsed.localeId });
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
            tokens.push(token('dateTime', dateTime, { symbol: dateTime[0].toLowerCase(), width: dateTime.length }));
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
        const simpleKind = ({ '@': 'text', '.': 'decimal', ',': 'comma', '%': 'percent', '/': 'fraction' })[character];
        if (simpleKind) {
            tokens.push(token(simpleKind, character));
            offset += 1;
            continue;
        }
        let end = offset + 1;
        while (end < source.length && !'["\\_*@.%,/0#?]'.includes(source[end])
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

function bracketToken(raw, content) {
    const conditional = /^(<=|>=|<>|=|<|>)(-?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)$/iu.exec(content);
    if (conditional)
        return token('condition', raw, { operator: conditional[1], value: Number(conditional[2]) });
    if (/^(?:black|blue|cyan|green|magenta|red|white|yellow|color\d+)$/iu.test(content))
        return token('color', raw, { name: content });
    if (/^[hms]+$/iu.test(content))
        return token('elapsedTime', raw, { symbol: content[0].toLowerCase(), width: content.length });
    if (content.startsWith('$')) {
        const separator = content.lastIndexOf('-');
        if (separator > 0 && /^[0-9A-F]+$/iu.test(content.slice(separator + 1))) {
            return token('locale', raw, {
                currency: content.slice(1, separator),
                localeId: content.slice(separator + 1).toUpperCase(),
            });
        }
    }
    return token('modifier', raw, { value: content });
}

function numberFormatSectionKind(source, tokens) {
    if (/^\s*general\s*$/iu.test(source))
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

function token(kind, raw, extra = {}) {
    return Object.freeze({ kind, raw, ...extra });
}

function selectSection(value, sections) {
    const conditions = sections.map(sectionCondition);
    if (conditions.some(Boolean)) {
        for (let index = 0; index < Math.min(3, sections.length); index += 1) {
            if (conditions[index]?.(value))
                return { section: sections[index], index, absolute: false };
        }
        const fallback = sections.findIndex((_, index) => index < 3 && !conditions[index]);
        return { section: fallback >= 0 ? sections[fallback] : 'General', index: fallback >= 0 ? fallback : 0, absolute: false };
    }
    if (value > 0 || sections.length === 1)
        return { section: sections[0], index: 0, absolute: false };
    if (value < 0)
        return { section: sections[1] ?? `-${sections[0]}`, index: sections[1] === undefined ? 0 : 1, absolute: sections.length > 1 };
    return { section: sections[2] ?? sections[0], index: sections[2] === undefined ? 0 : 2, absolute: false };
}

function sectionCondition(section) {
    const match = /\[(<=|>=|<>|=|<|>)(-?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)\]/iu.exec(section);
    if (!match)
        return undefined;
    const threshold = Number(match[2]);
    return (value) => ({ '<': value < threshold, '>': value > threshold, '<=': value <= threshold,
        '>=': value >= threshold, '=': value === threshold, '<>': value !== threshold })[match[1]];
}

function stripMetadata(section) {
    return section.replace(/\[(?:black|blue|cyan|green|magenta|red|white|yellow|color\d+|[<>=].*?|\$[^\]]*)\]/giu, '');
}

function displaySection(section) {
    return section.replace(/\[\$([^\]-]*)-([0-9A-F]+)\]/giu, (_match, currency) => `"${currency.replaceAll('"', '')}"`);
}

function removeScalingCommas(section) {
    const plain = removeQuoted(section);
    const match = /[0#?](?:[0#?,.]*[0#?])?(,+)(?=[^0#?]|$)/u.exec(plain);
    if (!match)
        return { section, count: 0 };
    const commaStart = match.index + match[0].length - match[1].length;
    return {
        section: section.slice(0, commaStart) + section.slice(commaStart + match[1].length),
        count: match[1].length,
    };
}

function formatEvaluation(text, sectionIndex, section) {
    return Object.freeze({
        text,
        sectionIndex,
        kind: section.kind,
        ...(section.color ? { color: section.color } : {}),
        ...(section.locale ? { locale: section.locale } : {}),
    });
}

function formatTextSection(value, tokens) {
    return tokens.map(token => {
        if (token.kind === 'text') return value;
        if (token.kind === 'literal') return token.value;
        if (token.kind === 'locale') return token.currency;
        if (token.kind === 'spacing') return ' ';
        if (['condition', 'color', 'fill', 'modifier'].includes(token.kind)) return '';
        return token.raw;
    }).join('');
}

function formatDecimal(value, section) {
    const unquoted = removeQuoted(section);
    const placeholder = /[0#?](?:[0#?,.]*[0#?])?/u.exec(unquoted);
    if (!placeholder)
        return literalText(section);
    const start = placeholder.index;
    const end = start + placeholder[0].length;
    const sourceStart = start;
    const sourceEnd = end;
    const pattern = placeholder[0];
    const decimalIndex = pattern.lastIndexOf('.');
    const decimals = decimalIndex < 0 ? '' : pattern.slice(decimalIndex + 1).replace(/[^0#?]/gu, '');
    const minimumDecimals = [...decimals].filter((character) => character === '0').length;
    const maximumDecimals = decimals.length;
    const integerPattern = decimalIndex < 0 ? pattern : pattern.slice(0, decimalIndex);
    const minimumIntegerDigits = Math.max(1, [...integerPattern].filter((character) => character === '0').length);
    const grouping = integerPattern.includes(',');
    let formatted = Math.abs(spreadsheetDisplayNumber(value)).toLocaleString('en-US', {
        useGrouping: grouping,
        minimumIntegerDigits,
        minimumFractionDigits: minimumDecimals,
        maximumFractionDigits: maximumDecimals,
    });
    if (value < 0)
        formatted = `-${formatted}`;
    return `${literalText(section.slice(0, sourceStart))}${formatted}${literalText(section.slice(sourceEnd))}`;
}

function formatScientific(value, section) {
    const match = /([0#]+)(?:\.([0#]+))?E([+-]?)(0+)/iu.exec(removeQuoted(section));
    const decimals = match?.[2]?.length ?? 0;
    const exponentDigits = match?.[4]?.length ?? 2;
    const [mantissa, exponent] = Math.abs(value).toExponential(decimals).split('e');
    const exponentNumber = Number(exponent);
    const exponentSign = exponentNumber < 0 ? '-' : match?.[3] === '+' ? '+' : '';
    const result = `${value < 0 ? '-' : ''}${mantissa.toUpperCase()}E${exponentSign}${String(Math.abs(exponentNumber)).padStart(exponentDigits, '0')}`;
    const bounds = numericPatternBounds(section);
    return `${literalText(section.slice(0, bounds.start))}${result}${literalText(section.slice(bounds.end))}`;
}

function formatFraction(value, section) {
    const match = /([#0?]+)\s+([?0#]+)\/([?0#]+|\d+)/u.exec(removeQuoted(section));
    if (!match)
        return formatDecimal(value, section);
    const fixedDenominator = /^\d+$/u.test(match[3]) ? Number(match[3]) : undefined;
    const denominatorDigits = match[3].length;
    const maxDenominator = fixedDenominator ?? Math.min(1_000_000, (10 ** denominatorDigits) - 1);
    const whole = Math.floor(Math.abs(value));
    const [numerator, denominator] = fixedDenominator === undefined
        ? closestFraction(Math.abs(value) - whole, maxDenominator)
        : [Math.round((Math.abs(value) - whole) * fixedDenominator), fixedDenominator];
    const sign = value < 0 ? '-' : '';
    const fraction = numerator === 0 ? `${whole}` : `${whole ? `${whole} ` : ''}${numerator}/${denominator}`;
    const bounds = { start: match.index, end: match.index + match[0].length };
    return `${literalText(section.slice(0, bounds.start))}${sign}${fraction}${literalText(section.slice(bounds.end))}`;
}

function closestFraction(value, maximum) {
    if (value === 0)
        return [0, 1];
    let bestNumerator = 0;
    let bestDenominator = 1;
    let bestError = Infinity;
    for (let denominator = 1; denominator <= maximum; denominator += 1) {
        const numerator = Math.round(value * denominator);
        const error = Math.abs(value - numerator / denominator);
        if (error < bestError) {
            bestNumerator = numerator;
            bestDenominator = denominator;
            bestError = error;
            if (error < Number.EPSILON)
                break;
        }
    }
    const divisor = greatestCommonDivisor(bestNumerator, bestDenominator);
    return [bestNumerator / divisor, bestDenominator / divisor];
}

function formatDateTime(serial, section, dateSystem, localeId) {
    if (/\[[hms]+\]/iu.test(section))
        return formatElapsed(serial, section);
    const visible = removeQuoted(section);
    const value = xlsxSerialToDateTime(serial, dateSystem);
    const secondsFormat = /(?:^|[^a-z\\])s{1,2}(\.0+)?(?![a-z])/iu.exec(visible);
    const parts = dateParts(secondsFormat ? roundDisplayedSeconds(serial, value, dateSystem, (secondsFormat[1]?.length ?? 1) - 1) : value);
    const usesAmPm = /AM\/PM|A\/P/iu.test(visible);
    const locale = xlsxNumberFormatLocale(localeId);
    let output = '';
    for (let index = 0; index < section.length;) {
        const quoted = quotedToken(section, index);
        if (quoted) {
            output += quoted.value;
            index = quoted.end;
            continue;
        }
        if (section[index] === '\\') {
            output += section[index + 1] ?? '';
            index += 2;
            continue;
        }
        if (section[index] === '_' || section[index] === '*') {
            index += Math.min(2, section.length - index);
            continue;
        }
        const remaining = section.slice(index);
        const ampm = /^(AM\/PM|A\/P)/iu.exec(remaining);
        if (ampm) {
            output += ampm[1].length === 3 ? (parts.hour >= 12 ? 'P' : 'A') : (parts.hour >= 12 ? 'PM' : 'AM');
            index += ampm[1].length;
            continue;
        }
        const token = /^(yyyy|yyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|\.0+)/iu.exec(remaining)?.[0];
        if (!token) {
            output += section[index];
            index += 1;
            continue;
        }
        output += dateTokenValue(token, parts, section, index, usesAmPm, locale);
        index += token.length;
    }
    return output;
}

function roundDisplayedSeconds(serial, value, dateSystem, precision) {
    const factor = 10 ** Math.min(9, precision);
    const seconds = value.hour * 3_600 + value.minute * 60 + value.second;
    const rounded = seconds * factor + Math.round(value.nanosecond / (1_000_000_000 / factor));
    const whole = Math.floor(rounded / factor);
    if (whole >= 86_400) return xlsxSerialToDateTime(Math.floor(serial) + 1, dateSystem);
    return { ...value, hour: Math.floor(whole / 3_600), minute: Math.floor(whole / 60) % 60,
        second: whole % 60, nanosecond: (rounded % factor) * (1_000_000_000 / factor) };
}

function formatElapsed(serial, section) {
    const totalSeconds = Math.round(Math.abs(serial) * 86_400);
    const hours = Math.floor(totalSeconds / 3_600);
    const minutes = Math.floor(totalSeconds / 60);
    const seconds = totalSeconds % 60;
    return literalText(section)
        .replace(/\[h+\]/iu, String(hours))
        .replace(/\[m+\]/iu, String(minutes))
        .replace(/\[s+\]/iu, String(totalSeconds))
        .replace(/mm/iu, String(Math.floor(totalSeconds / 60) % 60).padStart(2, '0'))
        .replace(/ss/iu, String(seconds).padStart(2, '0'));
}

function dateParts(value) {
    if (value.kind === 'timeOnly')
        return { ...value, year: 1900, month: 1, day: 0 };
    return value;
}

function dateTokenValue(token, parts, section, index, usesAmPm, locale) {
    const lower = token.toLowerCase();
    if (lower.startsWith('y'))
        return lower.length <= 2 ? String(parts.year % 100).padStart(2, '0') : String(parts.year).padStart(4, '0');
    if (lower.startsWith('d')) {
        const date = new Date(Date.UTC(parts.year, parts.month - 1, Math.max(1, parts.day)));
        if (lower.length === 1)
            return String(parts.day);
        if (lower.length === 2)
            return String(parts.day).padStart(2, '0');
        if (locale) return localizedDateName(locale, 'weekday', lower.length === 3 ? 'short' : 'long', date);
        return lower.length === 3 ? WEEKDAYS_SHORT[date.getUTCDay()] : WEEKDAYS_LONG[date.getUTCDay()];
    }
    if (lower.startsWith('h')) {
        const hour = usesAmPm ? (parts.hour % 12 || 12) : parts.hour;
        return lower.length === 2 ? String(hour).padStart(2, '0') : String(hour);
    }
    if (lower.startsWith('s'))
        return lower.length === 2 ? String(parts.second).padStart(2, '0') : String(parts.second);
    if (lower.startsWith('.'))
        return `.${String(parts.nanosecond ?? 0).padStart(9, '0').slice(0, lower.length - 1)}`;
    const before = removeQuoted(section.slice(Math.max(0, index - 3), index)).toLowerCase();
    const after = removeQuoted(section.slice(index + token.length, index + token.length + 3)).toLowerCase();
    const minutes = /h[: ]?$/u.test(before) || /^:?s/u.test(after);
    const number = minutes ? parts.minute : parts.month;
    if (!minutes && lower.length >= 3) {
        if (locale) return localizedDateName(locale, 'month', lower.length === 3 ? 'short' : lower.length === 4 ? 'long' : 'narrow',
            new Date(Date.UTC(2000, number - 1, 1)));
        return lower.length === 3 ? MONTHS_SHORT[number - 1] : lower.length === 4 ? MONTHS_LONG[number - 1] : MONTHS_LONG[number - 1][0];
    }
    return lower.length === 2 ? String(number).padStart(2, '0') : String(number);
}

function isDateTimeFormat(section) {
    const plain = removeQuoted(section).replace(/\[[^hms\]]+\]/giu, '');
    return /\[[hms]+\]|(?:^|[^A-Za-z])[ymdhs]+(?:[^A-Za-z]|$)|AM\/PM|A\/P/iu.test(plain);
}

function literalText(value) {
    let output = '';
    for (let index = 0; index < value.length;) {
        const quoted = quotedToken(value, index);
        if (quoted) {
            output += quoted.value;
            index = quoted.end;
        }
        else if (value[index] === '\\') {
            output += value[index + 1] ?? '';
            index += 2;
        }
        else if (value[index] === '_' || value[index] === '*') {
            index += Math.min(2, value.length - index);
        }
        else if (value[index] === '%') {
            output += '%';
            index += 1;
        }
        else if (!'0#?@'.includes(value[index])) {
            output += value[index];
            index += 1;
        }
        else {
            index += 1;
        }
    }
    return output;
}

function quotedToken(value, start) {
    if (value[start] !== '"')
        return undefined;
    const end = value.indexOf('"', start + 1);
    return { value: value.slice(start + 1, end < 0 ? value.length : end), end: end < 0 ? value.length : end + 1 };
}

function removeQuoted(value) {
    return value.replace(/"[^"]*"/gu, (match) => ' '.repeat(match.length)).replace(/\\./gu, '  ');
}

function sourceIndexMap(value) {
    const map = [];
    let quoted = false;
    for (let index = 0; index < value.length; index += 1) {
        if (value[index] === '"') {
            quoted = !quoted;
            continue;
        }
        if (value[index] === '\\') {
            index += 1;
            continue;
        }
        if (!quoted)
            map.push(index);
    }
    return map;
}

function numericPatternBounds(section) {
    const plain = removeQuoted(section);
    const start = plain.search(/[0#?]/u);
    let end = start;
    while (end < plain.length && /[0#?,.E+\-/? ]/iu.test(plain[end]))
        end += 1;
    return { start: Math.max(0, start), end };
}

function countUnescaped(value, character) {
    return [...removeQuoted(value)].filter((candidate) => candidate === character).length;
}

function generalNumber(value) {
    return spreadsheetDisplayNumber(value).toString();
}

function spreadsheetDisplayNumber(value) {
    // Match the 15 significant digits of SpreadsheetML's reference applications in the
    // visible decimal value. The parsed number and its serialized lexical stay intact.
    const rounded = Number(value.toPrecision(15));
    return Number.isFinite(rounded) ? rounded : value;
}

function greatestCommonDivisor(left, right) {
    while (right !== 0)
        [left, right] = [right, left % right];
    return Math.max(1, left);
}

const MONTHS_SHORT = Object.freeze(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']);
const MONTHS_LONG = Object.freeze(['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']);
const WEEKDAYS_SHORT = Object.freeze(['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']);
const WEEKDAYS_LONG = Object.freeze(['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']);

// Windows language identifiers used by authored [$-LCID] number formats.
export function xlsxNumberFormatLocale(localeId) {
    return localeId ? FORMAT_LOCALES.get(Number.parseInt(localeId, 16) & 0xffff) : undefined;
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
const dateNameFormatters = new Map();

function localizedDateName(locale, field, width, date) {
    const key = `${locale}:${field}:${width}`;
    let formatter = dateNameFormatters.get(key);
    if (!formatter) {
        formatter = new Intl.DateTimeFormat(locale, { [field]: width, calendar: 'gregory', timeZone: 'UTC' });
        dateNameFormatters.set(key, formatter);
    }
    return formatter.format(date);
}
