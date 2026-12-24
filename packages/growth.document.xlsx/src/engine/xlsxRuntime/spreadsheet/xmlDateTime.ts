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
// Check the calendar before accepting a dateTime. Date.parse by itself
// silently normalizes February 30, even when a workbook declares a zone.
export function xmlDateTime(raw:string|undefined){
  const match=raw&&/^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d):(\d\d)(?:\.(\d+))?(?:Z|[+-](\d\d):(\d\d))?$/u.exec(raw);
  if(!match||match[1]==='0000')return;
  const day=new Date(raw.slice(0,10)+'T00:00:00Z');
  if(!Number.isFinite(day.getTime())||day.toISOString().slice(0,10)!==raw.slice(0,10))return;
  const hour=Number(match[4]),minute=Number(match[5]),second=Number(match[6]);
  const zone=Number(match[8]??0),offset=Number(match[9]??0);
  if(hour>24||minute>59||second>59||hour===24&&(minute||second||/[1-9]/u.test(match[7]??''))||
      zone>14||offset>59||zone===14&&offset)return;
  return raw;
}

export function xmlInstant(value:string) {
  return Date.parse(/(?:Z|[+-]\d\d:\d\d)$/u.test(value)?value:value+'Z');
}
