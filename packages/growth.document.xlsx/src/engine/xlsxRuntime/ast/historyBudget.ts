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
import { isObject } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
// Logical bytes retained for undo/redo. The replay V8 size is metered
// separately by the session. These limits constrain individual sources of
// retention, not the heap size of the live workbook or shared AST nodes.
const categories = ['strings','objects','calculation','resources'] as const;
type Category = typeof categories[number];
type Charge = Record<Category, number>;
type Change = {
  changedNodeIds?:readonly string[];
  structuralChanges?:readonly {property?:string;before?:unknown;after?:unknown}[];
  changedParts?:readonly string[];
};
const zero = (): Charge => ({strings:0,objects:0,calculation:0,resources:0});

export function historyBudget(request:Partial<Charge> = {}) {
  if (!request || typeof request !== 'object' || isList(request) ||
      Object.keys(request).some(key=>!categories.some(category => category===key)))
    throw new TypeError('Invalid XLSX history budgets');
  const limits=zero(),usage=zero();
  for (const category of categories) {
    const value=request[category] ?? Infinity;
    if (value!==Infinity && (!Number.isSafeInteger(value) || value<0))
      throw new RangeError('Invalid XLSX history budget for '+category);
    limits[category]=value;
  }
  return {
    reset(){Object.assign(usage,zero());},
    update(charge:Charge,sign:1|-1) {
      for (const k of categories) usage[k]+=sign*charge[k];
    },
    exceeded(){return categories.some(k=>usage[k]>limits[k]);},
    inspect(){return {usage:{...usage},limits:{...limits}};},
  };
}

// Inspect only owned command payloads, changed IDs and formula cache
// deltas. No materialization of a resource or re-reading the package.
// Object slots use eight logical bytes each. Binary data and UTF-8 payloads
// are charged at their actual lengths. Shared inputs are counted once.
export function historyCharge(command:unknown,change:Change):Charge {
  const charge=zero();
  const seen=new Set<object>();
  function count(value:unknown,key:string,cache:boolean) {
    const field=cache?'calculation':'objects';
    if (typeof value==='string') {
      const binary=/base64$/iu.test(key);
      charge[cache?'calculation':binary?'resources':'strings']+=Buffer.byteLength(value,binary?'base64':'utf8');
    } else if (value && typeof value==='object') {
      if (seen.has(value)) return;
      seen.add(value);
      if (ArrayBuffer.isView(value)||value instanceof ArrayBuffer) {
        charge.resources+=value.byteLength;
      } else if (isList(value)) {
        charge[field]+=8*(1+value.length);
        for (const child of value) count(child,key,cache);
      } else if (isObject(value)) {
        charge[field]+=8;
        for (const k of Object.keys(value)) {
          charge[field]+=8+Buffer.byteLength(k);
          count(value[k],k,cache);
        }
      }
    }
  }
  count(command,'',false);
  for(const list of [change.changedNodeIds,change.changedParts])
    for(const key of list??[])charge.objects+=8+Buffer.byteLength(key);
  for(const item of change.structuralChanges??[]){
    if(item.property==='formulaCache'){
      charge.calculation+=16;
      count(item.before,'',true);
      count(item.after,'',true);
    } else charge.objects+=8;
  }
  return charge;
}
