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
// MS-XLSX 2.4.66 uses quotes at the item level, unlike the one
// string literal stored in a base SpreadsheetML formula1.
export function xlsxQuotedItems(raw:string):string[]|undefined {
  const items:string[]=[];
  let start=0;
  while(start<=raw.length){
    if(raw[start]!=='"'){
      const comma=raw.indexOf(',',start);
      const field=raw.slice(start,comma<0?raw.length:comma);
      if(field.includes('"'))return;
      items.push(field);
      if(comma<0)return items;
      start=comma+1;
      continue;
    }
    let value='',closed=false;
    for(let i=start+1;i<raw.length;i++){
      if(raw[i]!=='"'){value+=raw[i];continue}
      if(raw[i+1]==='"'){value+='"';i++;continue}
      if(i+1<raw.length&&raw[i+1]!==',')return;
      items.push(value);
      start=i+2;
      closed=true;
      break;
    }
    if(!closed)return;
  }
  return items;
}
export function formatXlsxQuotedItems(items:readonly string[]){
  return items.map(item=>'"'+item.replaceAll('"','""')+'"').join(',');
}
