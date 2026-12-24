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
const precision = ['year','month','day','hour','minute','second'] as const;

// Missing components carry precision, not a claim that the event occurred
// at midnight on January 1. No zone means no provable UTC instant.
export function describePdfDate(value:unknown) {
    if (value===undefined || value===null || value==='') return {state:'missing'} as const;
    const invalid={state:'invalid'} as const;
    if (typeof value!=='string') return invalid;
    const match=/^(?:D:)?(\d{4}(?:\d{2}){0,5})(Z|([+-])(\d{2})(?:'?(\d{2})'?)?)?$/u.exec(value);
    if (!match) return invalid;
    const [,digits='',zone,sign,hours='00',minutes='00'] = match;
    const year=Number(digits.slice(0,4)),field=(offset:number,initial=0)=>
        digits.length>offset ? Number(digits.slice(offset,offset+2)) : initial;
    const month=field(4,1),day=field(6,1),hour=field(8),minute=field(10),second=field(12);
    const leap=!(year%4) && (!!(year%100) || !(year%400));
    const days=[31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
    if (!year || month<1 || month>12 || day<1 || day>(days[month-1] ?? 0) || hour>23 || minute>59
        || second>59 || Number(hours)>23 || Number(minutes)>59) return invalid;
    const known = digits.length/2-2;
    const display=[digits.slice(0,4),...['-','-',' ',':',':'].slice(0,known)
        .map((separator,i)=>separator+digits.slice(4+i*2,6+i*2))].join('');
    const offset=(Number(hours)*60+Number(minutes))*(sign==='-' ? -1 : 1);
    const complete=known===5 && !!zone;
    const instant=new Date(0);
    instant.setUTCFullYear(year,month-1,day);
    instant.setUTCHours(hour,minute-offset,second,0);
    return {state:'valid',precision:precision[known],display,...(zone?{zone,offsetMinutes:offset}:{}),
        ...(complete?{epochMs:instant.getTime()}:{})} as const;
}

export function checkedPdfTimestamp(value:unknown) {
    const details=describePdfDate(value);
    if (details.state!=='valid' || details.epochMs===undefined || typeof value!=='string'
        || !/^D:\d{14}(?:Z|[+-]\d{2}'\d{2}')$/u.test(value))
        throw new TypeError('批注时间需要完整、有效的 PDF 日期、时分秒和明确时区。');
    return value;
}
