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
import { isObject, isList } from '@mokrew/contracts/field-values';
import { normalizeOoxmlCustomPropertyCommand } from '@mokrew/document/opc/ooxml/properties';
import { pptxScalarPropertyTypes, propertyScalar, type PptxPropertyValue } from '../ast/customPropertyValue.js';

const vector = new Set('variant i1 i2 i4 i8 ui1 ui2 ui4 ui8 r4 r8 lpstr lpwstr bstr date filetime bool cy error clsid'.split(' '));
const array = new Set('variant i1 i2 i4 int ui1 ui2 ui4 uint r4 r8 decimal bstr date bool cy error'.split(' '));
const guid = /^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/u;
const byteStreams = new Set(['blob','oblob','stream','ostream','storage','ostorage','vstream']);
const textTypes = new Set(['lpstr','lpwstr','bstr']);
const integerBits = new Map([['i1',8],['i2',16],['i4',32],['int',32],['i8',64],
  ['ui1',8],['ui2',16],['ui4',32],['uint',32],['ui8',64]]);

function invalid(): never {
  throw new TypeError('PPTX 自定义属性的类型、取值或容器结构无效。');
}

function isDateTime(text: string) {
  const match = /^(\d{4})-(\d{2})-(\d{2})T(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d(?:\.\d+)?(?:Z|[+-](?:(?:0\d|1[0-3]):[0-5]\d|14:00))?$/u.exec(text);
  if (!match || !Number(match[1])) return false;
  const date = new Date(text.slice(0,10)+'T00:00:00.000Z');
  return Number.isFinite(date.getTime()) && date.toISOString().slice(0,10)===text.slice(0,10);
}

function scalar(type: string, value: unknown): string {
  if (textTypes.has(type)) {
    if (typeof value!=='string' || value.length>32767 || /[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(value)) invalid();
    return value;
  }
  if (type==='bool') {
    if (typeof value==='boolean') return String(value);
    if (typeof value==='string' && ['true','false','0','1'].includes(value)) return value;
    invalid();
  }
  const bits = integerBits.get(type);
  if (bits) {
    const text = typeof value==='number' && Number.isSafeInteger(value) ? String(value) : value;
    if (typeof text!=='string' || !/^[+-]?\d{1,20}$/u.test(text)) invalid();
    const unsigned = type.startsWith('u');
    const limit = 1n << BigInt(bits-(unsigned ? 0 : 1));
    const n = BigInt(text);
    if (n < (unsigned ? 0n : -limit) || n >= limit) invalid();
    return text;
  }
  if (type==='r4' || type==='r8') {
    const text = typeof value==='number' ? String(value) : value;
    if (typeof text!=='string' || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(text)
        || !Number.isFinite(type==='r4'?Math.fround(Number(text)):Number(text))) invalid();
    return text;
  }
  if (typeof value!=='string') invalid();
  if (byteStreams.has(type)) {
    if (value.length%4 || Buffer.from(value,'base64').toString('base64')!==value) invalid();
  } else if (type==='decimal') {
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u.test(value) || !Number.isFinite(Number(value))) invalid();
  } else if (type==='date' || type==='filetime') {
    if (!isDateTime(value)) invalid();
  } else if (type==='cy') {
    if (!/^[ \t\r\n]*\d*\.\d{4}[ \t\r\n]*$/u.test(value)) invalid();
  } else if (type==='error') {
    if (!/^[ \t\r\n]*0x[0-9A-Za-z]{8}[ \t\r\n]*$/u.test(value)) invalid();
  } else if (type==='clsid') {
    if (!guid.test(value)) invalid();
  } else invalid();
  return value;
}

type Fields = Record<string,unknown>;
function build(raw: Fields, depth: number): PptxPropertyValue {
  const {type} = raw;
  if (typeof type!=='string' || depth>64) invalid();
  function allow(...keys:string[]) {
    if (Object.keys(raw).some(k=>k!=='type'&&!keys.includes(k))) invalid();
  }
  if (type==='empty' || type==='null') {
    allow();
    return Object.freeze({type});
  }
  if (type==='vector' || type==='array' || type==='variant') {
    const list = raw.children;
    if (!isList(list) || !list.length) invalid();
    const children = Object.freeze(Array.from(list,child=>{
      if (!isObject(child)) invalid();
      return build(child,depth+1);
    }));
    if (type==='variant') {
      allow('children');
      if (!depth || children.length!==1) invalid();
      return Object.freeze({type,children});
    }
    const {baseType,lBounds,uBounds,size} = raw;
    if (typeof baseType!=='string' || children.some(child=>child.type!==baseType)) invalid();
    if (type==='vector') {
      allow('children','baseType','size');
      if (!vector.has(baseType) || size!==undefined && size!==children.length) invalid();
      return Object.freeze({type,baseType,size:children.length,children});
    }
    allow('children','baseType','lBounds','uBounds');
    if (!array.has(baseType) || typeof lBounds!=='number' || typeof uBounds!=='number'
        || !Number.isInteger(lBounds) || !Number.isInteger(uBounds) || lBounds < -2147483648 || uBounds > 2147483647
        || uBounds-lBounds+1!==children.length) invalid();
    return Object.freeze({type,baseType,lBounds,uBounds,children});
  }
  if (type==='vstream' && raw.version!==undefined) {
    allow('text','version');
    if (typeof raw.version!=='string' || !guid.test(raw.version)) invalid();
    return Object.freeze({type,text:scalar(type,raw.text),version:raw.version});
  }
  allow('text');
  return Object.freeze({type,text:scalar(type,raw.text)});
}

type Change = {type:string;value:string|number|boolean;typedValue?:PptxPropertyValue};
export function customPropertyChange(command: import('../presentationTypes.js').PresentationEdit): {name:string;mutation:Change|null} {
  const type = command.valueType;
  if (command.remove===true || typeof type!=='string' || pptxScalarPropertyTypes.has(type)) {
    return normalizeOoxmlCustomPropertyCommand(command);
  }
  const {name} = normalizeOoxmlCustomPropertyCommand({...command,remove:true});
  const value = command.value;
  const fields = isObject(value)
    ? value : (type==='empty'||type==='null') && value==null ? {} : {text:value};
  if ('type' in fields && fields.type!==type) invalid();
  const typedValue = build({...fields,type},0);
  return {name,mutation:{type,typedValue,value:propertyScalar(typedValue)}};
}
