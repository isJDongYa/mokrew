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
export interface XlsxLocalDateTime {
  readonly year: number;
  readonly month: number;
  readonly day: number;
  readonly hour?: number;
  readonly minute?: number;
  readonly second?: number;
  readonly nanosecond?: number;
}

export type XlsxDateSystem = '1900' | '1904' | 'strict1900';

export type XlsxSerialDateTime =
  | Readonly<{ readonly kind: 'calendar'; readonly year: number; readonly month: number; readonly day: number } & XlsxTimeOfDay>
  | Readonly<{ readonly kind: 'excel1900LeapDay'; readonly year: 1900; readonly month: 2; readonly day: 29 } & XlsxTimeOfDay>
  | Readonly<{ readonly kind: 'timeOnly' } & XlsxTimeOfDay>;

export interface XlsxTimeOfDay {
  readonly hour: number;
  readonly minute: number;
  readonly second: number;
  readonly nanosecond: number;
}

export interface XlsxTimeOfDayInput {
  readonly hour?: number;
  readonly minute?: number;
  readonly second?: number;
  readonly nanosecond?: number;
}

export interface XlsxDurationInput {
  readonly negative?: boolean;
  readonly days?: number;
  readonly hours?: number;
  readonly minutes?: number;
  readonly seconds?: number;
  readonly nanoseconds?: number;
}

export interface XlsxDuration {
  readonly negative: boolean;
  readonly days: number;
  readonly hours: number;
  readonly minutes: number;
  readonly seconds: number;
  readonly nanoseconds: number;
}

const NANOSECONDS_PER_SECOND = 1_000_000_000;
const SECONDS_PER_DAY = 86_400;
const NANOSECONDS_PER_DAY = SECONDS_PER_DAY * NANOSECONDS_PER_SECOND;
const MAX_1900_SERIAL_DAY = 2_958_465;
const MAX_1904_SERIAL_DAY = 2_957_003;
const STRICT_EPOCH = daysFromCivil(1899, 12, 30);
const EPOCH_1900 = daysFromCivil(1899, 12, 31);
const EPOCH_1904 = daysFromCivil(1904, 1, 1);
const MARCH_1_1900 = daysFromCivil(1900, 3, 1);
/**
 * Converts a timezone-free civil date-time into SpreadsheetML's numeric serial.
 * Transitional 1900 retains the compatibility day 60. Strict 1900 uses
 * the proleptic Gregorian calendar and both 1904 variants share one epoch.
 */
export function xlsxDateTimeToSerial(value: XlsxLocalDateTime, dateSystem: XlsxDateSystem): number {
    assertDateSystem(dateSystem);
    const time = normalizeTime(value);
    let daySerial: number;
    if (value.year === 1900 && value.month === 2 && value.day === 29) {
        if (dateSystem !== '1900') {
            throw new RangeError('XLSX 1900-02-29 exists only in the 1900 compatibility date system');
        }
        daySerial = 60;
    }
    else {
        assertCalendarDate(value.year, value.month, value.day);
        const absoluteDay = daysFromCivil(value.year, value.month, value.day);
        if (dateSystem === '1900') {
            daySerial = absoluteDay - EPOCH_1900 + (absoluteDay >= MARCH_1_1900 ? 1 : 0);
            if (daySerial < 1 || daySerial > MAX_1900_SERIAL_DAY) {
                throw new RangeError('XLSX date is outside the 1900 date-system range');
            }
        }
        else {
            daySerial = absoluteDay - (dateSystem === '1904' ? EPOCH_1904 : STRICT_EPOCH);
        }
    }
    return daySerial + timeToNanoseconds(time) / NANOSECONDS_PER_DAY;
}
/** Converts a SpreadsheetML date-time serial without consulting the host timezone. */
export function xlsxSerialToDateTime(serial: number, dateSystem: XlsxDateSystem): XlsxSerialDateTime {
    assertDateSystem(dateSystem);
    const { day, time } = splitSerialDateTime(serial, dateSystem);
    if (dateSystem === '1900') {
        if (day === 0)
            return Object.freeze({ kind: 'timeOnly', ...time });
        if (day === 60) {
            return Object.freeze({
                kind: 'excel1900LeapDay', year: 1900, month: 2, day: 29, ...time,
            });
        }
        const date = civilFromDays(EPOCH_1900 + day - (day > 60 ? 1 : 0));
        return Object.freeze({ kind: 'calendar', ...date, ...time });
    }
    const date = civilFromDays((dateSystem === '1904' ? EPOCH_1904 : STRICT_EPOCH) + day);
    return Object.freeze({ kind: 'calendar', ...date, ...time });
}
/** Converts a timezone-free time of day to the fractional part of an XLSX numeric value. */
export function xlsxTimeToSerial(value: XlsxTimeOfDayInput): number {
    const time = normalizeTime(value);
    return timeToNanoseconds(time) / NANOSECONDS_PER_DAY;
}
/** Converts a signed elapsed duration to serial days. Durations are not calendar dates. */
export function xlsxDurationToSerial(value: XlsxDurationInput): number {
    if (!value || typeof value !== 'object')
        throw new TypeError('XLSX duration must be an object');
    if (value.negative !== undefined && typeof value.negative !== 'boolean') {
        throw new TypeError('XLSX duration negative must be a boolean');
    }
    const days = nonNegativeInteger(value.days ?? 0, 'duration days');
    const hours = boundedInteger(value.hours ?? 0, 0, 23, 'duration hours');
    const minutes = boundedInteger(value.minutes ?? 0, 0, 59, 'duration minutes');
    const seconds = boundedInteger(value.seconds ?? 0, 0, 59, 'duration seconds');
    const nanoseconds = boundedInteger(value.nanoseconds ?? 0, 0, NANOSECONDS_PER_SECOND - 1, 'duration nanoseconds');
    const fraction = (((hours * 60 + minutes) * 60 + seconds) * NANOSECONDS_PER_SECOND + nanoseconds) / NANOSECONDS_PER_DAY;
    const serial = days + fraction;
    if (!Number.isSafeInteger(days) || !Number.isFinite(serial) || serial > Number.MAX_SAFE_INTEGER) {
        throw new RangeError('XLSX duration exceeds the safe serial range');
    }
    return value.negative && serial !== 0 ? -serial : serial;
}
/** Decomposes signed serial days into an elapsed duration without applying a date epoch. */
export function xlsxSerialToDuration(serial: number): XlsxDuration {
    if (!Number.isFinite(serial))
        throw new TypeError('XLSX duration serial must be finite');
    const absolute = Math.abs(serial);
    if (absolute > Number.MAX_SAFE_INTEGER)
        throw new RangeError('XLSX duration serial exceeds the safe range');
    let days = Math.floor(absolute);
    let nanoseconds = Math.round((absolute - days) * NANOSECONDS_PER_DAY);
    if (nanoseconds >= NANOSECONDS_PER_DAY) {
        days += 1;
        nanoseconds = 0;
    }
    const time = timeFromNanoseconds(nanoseconds);
    return Object.freeze({
        negative: serial < 0,
        days,
        hours: time.hour,
        minutes: time.minute,
        seconds: time.second,
        nanoseconds: time.nanosecond,
    });
}
function splitSerialDateTime(serial: number, dateSystem: XlsxDateSystem): Readonly<{ day: number; time: XlsxTimeOfDay }> {
    if (!Number.isFinite(serial))
        throw new TypeError('XLSX date-time serial must be finite');
    const maximumDay = dateSystem === '1904' ? MAX_1904_SERIAL_DAY : MAX_1900_SERIAL_DAY;
    if (serial < xlsxMinimumSerial(dateSystem) || serial >= maximumDay + 1) {
        throw new RangeError(`XLSX date-time serial is outside the ${dateSystem} date-system range`);
    }
    let day = Math.floor(serial);
    let nanoseconds = Math.round((serial - day) * NANOSECONDS_PER_DAY);
    if (nanoseconds >= NANOSECONDS_PER_DAY) {
        day += 1;
        nanoseconds = 0;
    }
    if (day > maximumDay) {
        throw new RangeError(`XLSX date-time serial is outside the ${dateSystem} date-system range`);
    }
    return Object.freeze({ day, time: Object.freeze(timeFromNanoseconds(nanoseconds)) });
}
function normalizeTime(value: XlsxTimeOfDayInput): XlsxTimeOfDay {
    if (!value || typeof value !== 'object')
        throw new TypeError('XLSX time must be an object');
    return Object.freeze({
        hour: boundedInteger(value.hour ?? 0, 0, 23, 'time hour'),
        minute: boundedInteger(value.minute ?? 0, 0, 59, 'time minute'),
        second: boundedInteger(value.second ?? 0, 0, 59, 'time second'),
        nanosecond: boundedInteger(value.nanosecond ?? 0, 0, NANOSECONDS_PER_SECOND - 1, 'time nanosecond'),
    });
}
function timeToNanoseconds(value: XlsxTimeOfDay): number {
    return ((value.hour * 60 + value.minute) * 60 + value.second) * NANOSECONDS_PER_SECOND
        + value.nanosecond;
}
function timeFromNanoseconds(value: number): XlsxTimeOfDay {
    const wholeSeconds = Math.floor(value / NANOSECONDS_PER_SECOND);
    return {
        hour: Math.floor(wholeSeconds / 3_600),
        minute: Math.floor((wholeSeconds % 3_600) / 60),
        second: wholeSeconds % 60,
        nanosecond: value % NANOSECONDS_PER_SECOND,
    };
}
function assertCalendarDate(year: number, month: number, day: number): void {
    boundedInteger(year, 1, 9_999, 'date year');
    boundedInteger(month, 1, 12, 'date month');
    const lastDay = daysInMonth(year, month);
    boundedInteger(day, 1, lastDay, 'date day');
}
function daysInMonth(year: number, month: number): number {
    if (month === 2)
        return isGregorianLeapYear(year) ? 29 : 28;
    return month === 4 || month === 6 || month === 9 || month === 11 ? 30 : 31;
}
function isGregorianLeapYear(year: number): boolean {
    return year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
}
function boundedInteger(value: number, minimum: number, maximum: number, label: string): number {
    if (!Number.isSafeInteger(value) || value < minimum || value > maximum) {
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    }
    return value;
}
function nonNegativeInteger(value: number, label: string): number {
    if (!Number.isSafeInteger(value) || value < 0) {
        throw new RangeError(`XLSX ${label} must be a non-negative safe integer: ${value}`);
    }
    return value;
}
// Internal calculation key only. The workbook attribute and public AST
// continue to report the selected '1900' or '1904' date system.
export function xlsxCalendarSystem(workbook: { conformance?: string; properties: { dateSystem: XlsxDateSystem } }) {
    return workbook.conformance === 'strict' && workbook.properties.dateSystem === '1900'
        ? 'strict1900' : workbook.properties.dateSystem;
}
export function xlsxMinimumSerial(system: string) {
    return system === '1904' ? -695055 : system === 'strict1900' ? -693593 : 0;
}
function assertDateSystem(value: string): asserts value is XlsxDateSystem {
    if (value !== '1900' && value !== 'strict1900' && value !== '1904')
        throw new TypeError(`XLSX date system is invalid: ${value}`);
}
// Howard Hinnant's proleptic-Gregorian civil calendar algorithms, expressed with integer arithmetic.
// The result is an epoch-independent day count whose zero is 1970-01-01.
function daysFromCivil(year: number, month: number, day: number): number {
    const adjustedYear = year - (month <= 2 ? 1 : 0);
    const era = Math.floor(adjustedYear / 400);
    const yearOfEra = adjustedYear - era * 400;
    const adjustedMonth = month + (month > 2 ? -3 : 9);
    const dayOfYear = Math.floor((153 * adjustedMonth + 2) / 5) + day - 1;
    const dayOfEra = yearOfEra * 365 + Math.floor(yearOfEra / 4)
        - Math.floor(yearOfEra / 100) + dayOfYear;
    return era * 146_097 + dayOfEra - 719_468;
}
function civilFromDays(value: number): Readonly<{ year: number; month: number; day: number }> {
    const shifted = value + 719_468;
    const era = Math.floor(shifted / 146_097);
    const dayOfEra = shifted - era * 146_097;
    const yearOfEra = Math.floor((dayOfEra - Math.floor(dayOfEra / 1_460) + Math.floor(dayOfEra / 36_524)
        - Math.floor(dayOfEra / 146_096)) / 365);
    let year = yearOfEra + era * 400;
    const dayOfYear = dayOfEra - (365 * yearOfEra + Math.floor(yearOfEra / 4) - Math.floor(yearOfEra / 100));
    const monthIndex = Math.floor((5 * dayOfYear + 2) / 153);
    const day = dayOfYear - Math.floor((153 * monthIndex + 2) / 5) + 1;
    const month = monthIndex + (monthIndex < 10 ? 3 : -9);
    year += month <= 2 ? 1 : 0;
    return Object.freeze({ year, month, day });
}
