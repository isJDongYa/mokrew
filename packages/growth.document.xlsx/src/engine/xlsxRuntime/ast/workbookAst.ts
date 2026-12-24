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
import type { SpreadsheetSnapshot } from '../spreadsheet/spreadsheetTypes.js';
import { isList } from '../spreadsheet/array.js';
import { isGridVector } from './rowPages.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';

export const XLSX_WORKBOOK_AST_KIND = 'xlsx.workbook-ast';

export function assertXlsxWorkbookAst(ast: unknown): void {
  if (typeof ast !== 'object' || ast === null || !('kind' in ast) || ast.kind !== XLSX_WORKBOOK_AST_KIND
      || !('workbook' in ast) || !ast.workbook || !('worksheets' in ast) || !(ast.worksheets instanceof Map)) {
    throw new TypeError('XLSX workbook AST is invalid');
  }
}

export function createXlsxNodeMeta(nodeId: string, locator: string) {
  return createNodeMeta({ nodeId, sourceAnchor: { containerId: 'xlsx-package', locator }, dirtyState: 'clean', extensionSlots: [] });
}

export function markXlsxNodeEdited(meta: ReturnType<typeof createXlsxNodeMeta>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

export function freezeXlsxTree<T>(value: T): T {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  for (const key in value) if (Object.hasOwn(value,key)) freezeXlsxTree(value[key]);
  return Object.freeze(value);
}

// Object.freeze does not guard the internal slots of Map/Set. Give callers
// a read interface without those slots, even when the parent is already frozen.
// The backing collection must never escape via forEach's third argument.
const exposed = new WeakMap<object,object>();
function immutable(): never {
  throw new TypeError('A workbook snapshot is read-only');
}
function collectionView<K,V>(source: Map<K,V> | Set<K>) {
  const view = {};
  Reflect.setPrototypeOf(view,source instanceof Map ? Map.prototype : Set.prototype);
  exposed.set(source,view);
  const data = source instanceof Map ? new Map<K|object,V|K|object>() : new Set<K|object>();
  if (data instanceof Map) {
    for (const [key,item] of source.entries()) data.set(exposeMember(key),exposeMember(item));
    Object.defineProperties(view,{get:{value:data.get.bind(data)},set:{value:immutable}});
  } else {
    for (const item of source.keys()) data.add(exposeMember(item));
    Object.defineProperty(view,'add',{value:immutable});
  }
  Object.defineProperties(view,{
    size:{value:data.size}, has:{value:data.has.bind(data)},
    keys:{value:data.keys.bind(data)}, values:{value:data.values.bind(data)},
    entries:{value:data.entries.bind(data)}, [Symbol.iterator]:{value:data[Symbol.iterator].bind(data)},
    forEach:{value:(visit:(item:V|K|object,key:K|object,collection:object)=>void,receiver?:unknown)=>{
      if (typeof visit !== 'function') throw new TypeError('Expected a callback');
      data.forEach((item,key)=>Reflect.apply(visit,receiver,[item,key,view]));
    }},
    delete:{value:immutable}, clear:{value:immutable},
  });
  return Object.freeze(view);
}


function exposeMember<T>(value:T): T | object {
  if (!value || typeof value !== 'object' || isGridVector(value)) return value;
  const prior = exposed.get(value);
  if (prior) return prior;
  if (value instanceof Map || value instanceof Set) return collectionView(value);
  if (ArrayBuffer.isView(value) || value instanceof ArrayBuffer) return structuredClone(value);
  const result = exposeRecord(value, () => {
    if (isList(value)) return value.slice();
    const copy = {};
    Reflect.setPrototypeOf(copy,Reflect.getPrototypeOf(value));
    return Object.assign(copy,value);
  });
  exposed.set(value,result);
  return result;
}

// Share unchanged records and paged row sources. Copy only the paths
// leading to a new collection view, preserving sparse arrays and metadata.
function exposeRecord<T extends object, C extends object>(source:T, clone:()=>C) {
  let copy:C | undefined;
  for (const key in source) {
    if (!Object.hasOwn(source,key)) continue;
    const item = source[key];
    const next = exposeMember(item);
    if (next === item) continue;
    copy ??= clone();
    Object.defineProperty(copy,key,{value:next,enumerable:true});
  }
  return Object.freeze(copy ?? source);
}

const workbooks = new WeakMap<SpreadsheetSnapshot, Readonly<SpreadsheetSnapshot>>();

export function exposeXlsxSnapshot(value: SpreadsheetSnapshot | undefined) {
  if (!value) return;
  const prior = workbooks.get(value);
  if (prior) return prior;
  const result = exposeRecord(value, () => ({...value}));
  workbooks.set(value,result);
  return result;
}

export function exposeXlsxChange<T extends object>(change:T) {
  return exposeRecord(change, () => ({...change}));
}
