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
import { itemAt } from '@mokrew/contracts/field-values';
import {parseXlsxCellRangeReference,parseXlsxCellReference} from '../spreadsheet/cellReference.js';

// The long-identifier rule appends a non-numeric suffix before
// comparing values. Match its complete shape, never an arbitrary SUMPRODUCT.
const pattern=/^=?AND\(SUMPRODUCT\(IFERROR\(1\*\(\((\$[A-Z]{1,3}\$\d+(?::\$[A-Z]{1,3}\$\d+)?)&"x"\)=\(([A-Z]{1,3}\d+)&"x"\)\),0\)\)>1,NOT\(ISBLANK\(\2\)\)\)$/iu;

export function duplicateExpression(expression:unknown) {
  if (typeof expression!=='string') return;
  const match=pattern.exec(expression);
  if(!match)return;
  try{
    const area=parseXlsxCellRangeReference(itemAt(match,1).replaceAll('$',''));
    parseXlsxCellReference(itemAt(match,2));
    return {area,anchor:itemAt(match,2).toUpperCase()};
  }catch{return}
}

export function duplicateKey(value:unknown) {
  if(value===null||value===undefined||value==='')return;
  return String(value).toLocaleLowerCase('und');
}

export function duplicateValidation(rule:{type?:string;errorTitle?:string;formula1?:string}) {
  return rule.type==='custom'&&['重复录入','拒绝重复输入','Reject duplicate entries'].includes(rule.errorTitle??'')&&
    /^=?COUNTIF\(\$[A-Z]{1,3}\$\d+(?::\$[A-Z]{1,3}\$\d+)?,[A-Z]{1,3}\d+\)(?:<=1|<2)$/iu.test(rule.formula1??'');
}
