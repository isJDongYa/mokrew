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
import { optionalField } from '@mokrew/contracts/field-values';
import { xlsxMinimumSerial, xlsxDateTimeToSerial, xlsxSerialToDateTime } from './dateSerial.js';

export type DateSystem = '1900' | '1904' | 'strict1900';
import type { FormulaValue as Value } from './calculationTypes.js';
export type CivilDate = { year: number; month: number; day: number };
type DateError = '#NUM!' | '#VALUE!';
type CalendarResult = number | DateError;

const secondsPerDay = 86_400;
const months = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const parts = { YEAR: 'year', MONTH: 'month', DAY: 'day', HOUR: 'hour', MINUTE: 'minute', SECOND: 'second' } as const;
const workdayFunctions = new Set(['NETWORKDAYS', 'NETWORKDAYS.INTL', 'WORKDAY', 'WORKDAY.INTL']);
const pairedDates = new Set(['DAYS', 'DAYS360', 'DATEDIF', 'YEARFRAC', 'EDATE', 'EOMONTH', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM']);
const mod = (number: number, modulus: number) => (number % modulus + modulus) % modulus;
const isLeap = (year: number) => year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
const scalar = (value?: Value): Exclude<Value, { kind: 'array' }> => value?.kind === 'array' ? scalar(value.rows[0]?.[0]) : value ?? { kind: 'blank' };

function maxSerial(system: DateSystem): number {
  return system === '1904' ? 2_957_003 : 2_958_465;
}

export function monthLength(year: number, month: number, system: DateSystem): number {
  if (month === 2) return isLeap(year) || (year === 1900 && system === '1900') ? 29 : 28;
  return [4, 6, 9, 11].includes(month) ? 30 : 31;
}

export function parseDateText(value: string, system: DateSystem, currentYear: () => number, requireDate = false): number | undefined {
  const parsed = parseDateParts(value, system, currentYear);
  if (!parsed || (requireDate && parsed.date === undefined)) return undefined;
  return (parsed.date ?? 0) + (parsed.time ?? 0);
}

// Keep time separate until a full serial is requested. Adding and subtracting
// the day loses fractional seconds near the upper limit of the calendar.
function parseDateParts(value: string, system: DateSystem, currentYear: () => number): {date?: number;time?: number} | undefined {
  const input = value.trim();
  const time = /(?:^|[ T])(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,9}))?)?(?:\s*([ap]m))?$/iu.exec(input);
  let fraction: number | undefined;
  if (time) {
    let hours = Number(time[1]);
    const minutes = Number(time[2]);
    const seconds = Number(time[3] ?? 0);
    if (hours > 23 || minutes > 59 || seconds > 59) return undefined;
    if (time[5]) {
      if (hours < 1 || hours > 12) return undefined;
      hours = hours % 12 + (time[5].toLowerCase() === 'pm' ? 12 : 0);
    }
    fraction = (hours * 3600 + minutes * 60 + seconds + Number('0.' + (time[4] ?? '0'))) / secondsPerDay;
  }
  const date = (time ? input.slice(0, time.index) : input).trim();
  if (!date) return time ? { ...optionalField('time', fraction) } : undefined;
  const iso = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/u.exec(date);
  const numeric = /^(\d{1,2})[-/](\d{1,2})(?:[-/](\d{2}|\d{4}))?$/u.exec(date);
  const dayFirst = /^(\d{1,2})[-\s]+([A-Za-z]+)(?:[-,\s]+(\d{2}|\d{4}))?$/u.exec(date);
  const monthFirst = /^([A-Za-z]+)[-\s]+(\d{1,2})(?:[-,\s]+(\d{2}|\d{4}))?$/u.exec(date);
  const name = (dayFirst?.[2] ?? monthFirst?.[1])?.toLowerCase();
  const rawYear = iso?.[1] ?? numeric?.[3] ?? dayFirst?.[3] ?? monthFirst?.[3];
  if (!iso && !numeric && !name) return undefined;
  let year = rawYear ? Number(rawYear) : currentYear();
  if (rawYear?.length === 2) year += year < 30 ? 2000 : 1900;
  const month = name ? months.findIndex(full => name === full || name === full.slice(0, 3)) + 1 : Number(iso?.[2] ?? numeric?.[1]);
  const day = Number(iso?.[3] ?? numeric?.[2] ?? dayFirst?.[1] ?? monthFirst?.[2]);
  try { return { date: xlsxDateTimeToSerial({ year, month, day }, system), ...optionalField('time', fraction) }; }
  catch { return undefined; }
}

function numericValue(value: ReturnType<typeof scalar>): number | undefined {
  if (value.kind === 'number') return value.value;
  if (value.kind === 'boolean') return Number(value.value);
  if (value.kind === 'blank') return 0;
  if (value.kind === 'text' && value.value.trim() && Number.isFinite(Number(value.value))) return Number(value.value);
  return undefined;
}

function toSerial(value: Value | undefined, system: DateSystem, year: () => number): CalendarResult {
  const cell = scalar(value);
  const serial = numericValue(cell) ?? (cell.kind === 'text' ? parseDateText(cell.value, system, year) : undefined);
  if (serial === undefined) return '#VALUE!';
  return Number.isFinite(serial) && serial >= xlsxMinimumSerial(system) && serial < maxSerial(system) + 1 ? serial : '#NUM!';
}

function civil(serial: number, system: DateSystem): CivilDate {
  const date = xlsxSerialToDateTime(Math.floor(serial), system);
  return date.kind === 'timeOnly' ? { year: 1900, month: 1, day: 0 } : date;
}

function serialOrZero(date: CivilDate, system: DateSystem): number {
  if (date.year === 1900 && date.month === 1 && date.day === 0 && system === '1900') return 0;
  return xlsxDateTimeToSerial(date, system);
}

function datePart(part: keyof typeof parts, serial: number, system: DateSystem): number {
  if (part === 'YEAR' || part === 'MONTH' || part === 'DAY') return civil(serial, system)[parts[part]];
  const fraction = (serial - Math.floor(serial)) * secondsPerDay;
  const nearest = Math.round(fraction);
  const seconds = (Math.abs(nearest - fraction) <= Math.max(Math.abs(serial), 1) * Number.EPSILON * secondsPerDay ? nearest : Math.floor(fraction)) % secondsPerDay;
  if (part === 'HOUR') return Math.floor(seconds / 3600);
  if (part === 'MINUTE') return Math.floor(seconds / 60) % 60;
  return seconds % 60;
}

function weekday(serial: number, system: DateSystem): number {
  return mod(serial + (system === '1904' ? 4 : -2), 7);
}

function firstWeekday(flag: number, day: boolean): number | undefined {
  if (flag === 1) return 6;
  if (flag === 2 || day && flag === 3) return 0;
  return flag >= 11 && flag <= 17 ? flag - 11 : undefined;
}

function isoWeek(date: CivilDate): number {
  const oneDay = 86_400_000;
  // Date.UTC maps 0..99 to 1900..1999; setUTCFullYear keeps the actual year.
  const thursday = new Date(0);
  thursday.setUTCFullYear(date.year,date.month-1,date.day);
  thursday.setUTCDate(thursday.getUTCDate() + 3 - mod(thursday.getUTCDay() - 1, 7));
  const first = new Date(0);
  first.setUTCFullYear(thursday.getUTCFullYear(),0,1);
  return 1 + Math.floor((thursday.valueOf() - first.valueOf()) / (7 * oneDay));
}

export function days360(left: CivilDate, right: CivilDate, european: boolean, yearFraction = false): number {
  const february = (date: CivilDate) => date.month === 2 && date.day >= 28;
  const start = left.day === 31 || yearFraction && february(left) ? 30 : left.day;
  let end = right.day;
  if (yearFraction && february(right)) end = 30;
  if (end === 31 && (european || (yearFraction ? !february(left) : start >= 30))) end = 30;
  return 360 * (right.year - left.year) + 30 * (right.month - left.month) + end - start;
}

function dateDifference(start: number, end: number, unit: string, system: DateSystem): CalendarResult {
  // P1 §18.17.7.75 requires a non-empty interval.
  if (end <= start) return '#NUM!';
  const a = civil(start, system);
  const b = civil(end, system);
  const completeMonths = (b.year - a.year) * 12 + b.month - a.month - Number(b.day < a.day);
  if (unit === 'D') return end - start;
  if (unit === 'M') return completeMonths;
  if (unit === 'Y') return Math.floor(completeMonths / 12);
  if (unit === 'YM') return completeMonths % 12;
  if (unit === 'MD') {
    if (b.day >= a.day) return b.day - a.day;
    const preceding = b.month === 1 ? 12 : b.month - 1;
    return monthLength(b.year - Number(preceding === 12), preceding, system) + b.day - a.day;
  }
  if (unit !== 'YD') return '#NUM!';
  const year = b.year - Number(b.month < a.month || b.month === a.month && b.day < a.day);
  const day = Math.min(a.day, monthLength(year, a.month, system));
  return end - serialOrZero({ year, month: a.month, day }, system);
}

function yearFraction(start: number, end: number, basis: number, system: DateSystem): CalendarResult {
  const [low, high] = [Math.min(start, end), Math.max(start, end)];
  const a = civil(low, system);
  const b = civil(high, system);
  if (basis === 0 || basis === 4) return days360(a, b, basis === 4, true) / 360;
  if (basis === 2 || basis === 3) return (high - low) / (basis === 2 ? 360 : 365);
  if (basis !== 1) return '#NUM!';
  const years = b.year - a.year + 1;
  const leapThrough = (year: number) => Math.floor(year / 4) - Math.floor(year / 100) + Math.floor(year / 400);
  const leapYears = leapThrough(b.year) - leapThrough(a.year - 1) + Number(a.year === 1900 && system === '1900');
  return (high - low) / (365 + leapYears / years);
}

function weekendMask(value: ReturnType<typeof scalar>): readonly boolean[] | DateError {
  if (value.kind === 'text' && /^[01]{7}$/u.test(value.value)) return [...value.value].map(day => day === '1');
  if (value.kind === 'text') return '#VALUE!';
  const code = value.kind === 'blank' ? 1 : numericValue(value);
  if (code === undefined || !Number.isInteger(code)) return '#NUM!';
  if (code >= 1 && code <= 7) return Array.from({ length: 7 }, (_, day) => day === mod(code + 4, 7) || day === mod(code + 5, 7));
  if (code >= 11 && code <= 17) return Array.from({ length: 7 }, (_, day) => day === mod(code - 12, 7));
  return '#NUM!';
}

function workdays(name: string, args: readonly Value[], system: DateSystem, year: () => number): CalendarResult {
  const international = name.endsWith('.INTL');
  if (args.length < 2 || args.length > (international ? 4 : 3)) return '#VALUE!';
  const rawStart = toSerial(args[0], system, year);
  if (typeof rawStart !== 'number') return rawStart;
  const start = Math.floor(rawStart);
  const weekend = weekendMask(scalar(international ? args[2] : undefined));
  if (typeof weekend === 'string') return weekend;
  const workPerWeek = 7 - weekend.filter(Boolean).length;
  const isWork = (serial: number) => !weekend[weekday(serial, system)];
  const holidayInput = args[international ? 3 : 2];
  const holidays = new Set<number>();
  for (const value of holidayInput?.kind === 'array' ? holidayInput.rows.flat() : holidayInput ? [holidayInput] : []) {
    if (value.kind === 'blank') continue;
    const serial = toSerial(value, system, year);
    if (typeof serial !== 'number') return serial;
    const day = Math.floor(serial);
    if (isWork(day)) holidays.add(day);
  }
  function countDays(first: number, last: number): number {
    const total = last - first + 1;
    const weeks = Math.floor(total / 7);
    let count = weeks * workPerWeek;
    for (let day = first + weeks * 7; day <= last; day++) if (isWork(day)) count++;
    return count;
  }
  if (name.startsWith('NETWORKDAYS')) {
    const endDate = toSerial(args[1], system, year);
    if (typeof endDate !== 'number') return endDate;
    const end = Math.floor(endDate);
    const first = Math.min(start, end);
    const last = Math.max(start, end);
    let count = countDays(first, last);
    for (const day of holidays) if (day >= first && day <= last) count--;
    return end < start ? -count : count;
  }
  const amount = numericValue(scalar(args[1]));
  if (amount === undefined) return '#VALUE!';
  if (!workPerWeek) return '#VALUE!';
  const offset = Math.trunc(amount);
  if (offset === 0) return start;
  const direction = Math.sign(offset);
  function advance(date: number, days: number): number {
    const completeWeeks = Math.floor((days - 1) / workPerWeek);
    date += direction * completeWeeks * 7;
    for (let remaining = days - completeWeeks * workPerWeek; remaining > 0;) {
      date += direction;
      if (isWork(date)) remaining--;
    }
    return date;
  }
  if (Math.abs(offset) > maxSerial(system) - xlsxMinimumSerial(system)) return '#NUM!';
  let end = advance(start, Math.abs(offset));
  for (const holiday of [...holidays].sort((a, b) => direction * (a - b))) {
    if (direction * (holiday - start) > 0 && direction * (end - holiday) >= 0) end = advance(end, 1);
  }
  return end >= xlsxMinimumSerial(system) && end <= maxSerial(system) ? end : '#NUM!';
}

export function evaluateXlsxCalendar(name: string, args: readonly Value[], system: DateSystem, currentYear: () => number): CalendarResult | undefined {
  if (workdayFunctions.has(name)) return workdays(name, args, system, currentYear);
  if (name === 'DATEVALUE' || name === 'TIMEVALUE') {
    const input = scalar(args[0]);
    if (args.length !== 1 || input.kind !== 'text') return '#VALUE!';
    const parsed = parseDateParts(input.value, system, currentYear);
    if (!parsed) return '#VALUE!';
    return name === 'DATEVALUE' ? parsed.date ?? 0 : parsed.time ?? '#VALUE!';
  }
  const part = name === 'YEAR' || name === 'MONTH' || name === 'DAY' || name === 'HOUR' || name === 'MINUTE' || name === 'SECOND';
  if (!(part || pairedDates.has(name))) return undefined;
  if (!args.length) return '#VALUE!';
  const date = toSerial(args[0], system, currentYear);
  if (typeof date !== 'number') return date;
  if (part) return args.length === 1 ? datePart(name, date, system) : '#VALUE!';
  const start = Math.floor(date);
  const startCivil = civil(start, system);
  if (name === 'WEEKDAY' || name === 'WEEKNUM' || name === 'ISOWEEKNUM') {
    if (args.length > (name === 'ISOWEEKNUM' ? 1 : 2)) return '#VALUE!';
    const mode = args.length === 1 || scalar(args[1]).kind === 'blank' ? 1 : numericValue(scalar(args[1]));
    if (mode === undefined) return '#VALUE!';
    const flag = Math.trunc(mode);
    if (name === 'ISOWEEKNUM' || name === 'WEEKNUM' && flag === 21) return isoWeek(startCivil);
    const first = firstWeekday(flag, name === 'WEEKDAY');
    if (first === undefined) return '#NUM!';
    if (name === 'WEEKDAY') return mod(weekday(start, system) - first, 7) + Number(flag !== 3);
    const january = system === '1904' && startCivil.year === 1904 ? 0 : serialOrZero({ year: startCivil.year, month: 1, day: 1 }, system);
    return 1 + Math.floor((start - january + mod(weekday(january, system) - first, 7)) / 7);
  }
  if (name === 'EDATE' || name === 'EOMONTH') {
    const offset = numericValue(scalar(args[1]));
    if (args.length !== 2 || offset === undefined) return '#VALUE!';
    const total = startCivil.year * 12 + startCivil.month - 1 + Math.trunc(offset);
    const year = Math.floor(total / 12);
    const month = mod(total, 12) + 1;
    const lastDay = monthLength(year, month, system);
    const day = name === 'EOMONTH' ? lastDay : Math.min(lastDay, startCivil.day);
    try { return serialOrZero({ year, month, day }, system); }
    catch { return '#NUM!'; }
  }
  if (args.length < 2 || args.length > 3 || name === 'DAYS' && args.length !== 2 || name === 'DATEDIF' && args.length !== 3) return '#VALUE!';
  const dateEnd = toSerial(args[1], system, currentYear);
  if (typeof dateEnd !== 'number') return dateEnd;
  const end = Math.floor(dateEnd);
  const option = scalar(args[2]);
  if (name === 'DAYS') {
    // DAYS subtracts numeric arguments directly. Text dates are interpreted
    // as DATEVALUE, discarding their time component.
    return (scalar(args[0]).kind === 'text' ? start : date) - (scalar(args[1]).kind === 'text' ? end : dateEnd);
  }
  if (name === 'DATEDIF') return option.kind === 'text' ? dateDifference(start, end, option.value.toUpperCase(), system) : '#NUM!';
  const flag = option.kind === 'text' && /^(true|false)$/iu.test(option.value) ? Number(option.value.toLowerCase() === 'true') : numericValue(option);
  if (flag === undefined) return '#VALUE!';
  if (name === 'DAYS360') return days360(startCivil, civil(end, system), flag !== 0);
  return yearFraction(start, end, Math.trunc(flag), system);
}
