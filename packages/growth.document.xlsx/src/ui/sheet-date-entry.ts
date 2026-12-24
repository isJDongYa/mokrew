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
import { xlsxDateTimeToSerial, type XlsxDateSystem } from '@mokrew/xlsx-shared/date-serial';

export type SheetDateOrder = 'year-month-day' | 'month-day-year' | 'day-month-year';
export const sheetDateOrders = ['year-month-day','month-day-year','day-month-year'] as const;

export function parseSheetDateEntry(source: string, order: SheetDateOrder, dateSystem: XlsxDateSystem) {
  const match = /^(\d{1,4})([./-])(\d{1,2})\2(\d{1,4})(?: (\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,9}))?)?)?$/u.exec(source.trim());
  if (!match?.[1] || !match[3] || !match[4]) return;
  const [first, second, last] = [match[1],match[3],match[4]];
  if (order === 'year-month-day' ? first.length !== 4 || last.length > 2 : last.length !== 4 || first.length > 2) return;
  const [year, month, day] = order === 'year-month-day' ? [first, second, last]
    : order === 'month-day-year' ? [last, first, second] : [last, second, first];
  try {
    const value = xlsxDateTimeToSerial({year:Number(year),month:Number(month),day:Number(day),hour:Number(match[5]??0),minute:Number(match[6]??0),
      second:Number(match[7]??0),nanosecond:Number((match[8]??'').padEnd(9,'0'))},dateSystem);
    const format = order === 'year-month-day' ? 'yyyy/mm/dd' : order === 'month-day-year' ? 'mm/dd/yyyy' : 'dd/mm/yyyy';
    return { value, format:match[5]?format+' hh:mm:ss':format };
  } catch { return undefined }
}
