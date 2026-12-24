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
import type { XlsxDateSystem } from '@mokrew/xlsx-shared/date-serial';
export * from '@mokrew/xlsx-shared/date-serial';

import { xlsxDateTimeToSerial } from '@mokrew/xlsx-shared/date-serial';

// An ISO value with no offset denotes wall time, independent of the host zone.
// Apply explicit offsets before selecting the serial day (including the 1900 gap).
export function xlsxIsoDateSerial(iso:string, dateSystem:XlsxDateSystem) {
    const parts = /^(\d{4,})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d)(?:\.(\d+))?(Z|[+-]\d\d:\d\d)?)?$/u.exec(iso);
    if (!parts) throw new RangeError('Invalid XLSX ISO date');
    const [,year,month,day,hour='00',minute='00',second='00',fraction='',zone='Z'] = parts;
    const instant = new Date(year+'-'+month+'-'+day+'T'+hour+':'+minute+':'+second+zone);
    if (!Number.isFinite(instant.getTime())) throw new RangeError('XLSX ISO date outside the supported calendar');
    return xlsxDateTimeToSerial({
        year:instant.getUTCFullYear(),month:instant.getUTCMonth()+1,day:instant.getUTCDate(),
        hour:instant.getUTCHours(),minute:instant.getUTCMinutes(),second:instant.getUTCSeconds(),
        nanosecond:Number(fraction.slice(0,9).padEnd(9,'0')),
    }, dateSystem);
}
