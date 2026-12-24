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
import {roundXlsxDecimal} from './formulaMath.js';

// Council Regulation (EC) No 2866/98, Article 1. Units per EUR; the
// EUROCONVERT add-in documents this subset and its calculation precision.
const rates=new Map<string,number>([
  ['EUR',1],['BEF',40.3399],['LUF',40.3399],['DEM',1.95583],['ESP',166.386],['FRF',6.55957],
  ['IEP',0.787564],['ITL',1936.27],['NLG',2.20371],['ATS',13.7603],['PTE',200.482],
  ['FIM',5.94573],['GRD',340.75],['SIT',239.64],
]);
const integerCurrencies=new Set(['BEF','LUF','ESP','ITL','PTE','GRD']);

export function convertEuro(value:number|undefined,source:string,target:string,full:boolean,precision?:number) {
  const from=source.toUpperCase(),to=target.toUpperCase();
  const unit=rates.get(from),output=rates.get(to);
  if (!unit || !output || value===undefined ||
      precision!==undefined && (!Number.isInteger(precision)||precision<3)) return '#VALUE!';
  if (from===to) return value;
  let euro=value/unit;
  if (from!=='EUR' && precision!==undefined && precision<17 && euro!==0)
    euro=roundXlsxDecimal(euro,precision-1-Math.floor(Math.log10(Math.abs(euro))));
  const converted=euro*output;
  if (!Number.isFinite(converted)) return '#NUM!';
  return full?converted:roundXlsxDecimal(converted,integerCurrencies.has(to)?0:2);
}
