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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import type { OoxmlXmlElement as Element } from '@mokrew/document/opc/ooxml/index';

const attr=(node:Element,key:string):string|undefined=>getOoxmlAttribute(node,'',key);
const children=(node:Element,name?:string):Element[]=>childOoxmlElements(node,node.name.namespaceUri,name);
const invalid=(node:Element,key:string)=>new Error('Invalid XLSX MDX metadata '+node.name.localName+'/@'+key);
function index(node:Element,key:string) {
  const raw=attr(node,key)?.trim()??'';
  if (!/^\+?\d+$/u.test(raw) || Number(raw)>0xFFFF_FFFF) throw invalid(node,key);
  return Number(raw);
}
function count(node:Element,key:string,actual:number) {
  if (attr(node,key)!==undefined && index(node,key)!==actual) throw invalid(node,key);
}
function enumValue(node:Element,key:string,allowed:readonly string[],fallback?:string) {
  const raw=attr(node,key)??fallback;
  if (raw===undefined || !allowed.includes(raw)) throw invalid(node,key);
  return raw;
}
function flag(node:Element,key:string) {
  const raw=attr(node,key)?.trim()??'0';
  if (raw==='0'||raw==='false') return false;
  if (raw==='1'||raw==='true') return true;
  throw invalid(node,key);
}

// §18.9.5–16. XLMDX uses a separate, zero-based string store. In
// particular, a format string (si) and a built-in format ID (fi) differ.
export function parseMetadataMdx(store:Element|undefined,catalog:Element|undefined) {
  const strings=store ? children(store,'s').map(item=>{
    const value=attr(item,'v');
    if (value===undefined) throw invalid(item,'v');
    return decodeSpreadsheetText(value);
  }) : [];
  if (store) {
    if (!strings.length) throw new Error('XLSX metadataStrings requires at least one string');
    count(store,'count',strings.length);
  }
  function lookup(node:Element,key:string) {
    const id=index(node,key);
    const value=strings[id];
    if (value===undefined) throw invalid(node,key);
    return Object.freeze({index:id,value});
  }
  function details(node:Element) {
    const tag=node.name.localName;
    if (tag==='p' || tag==='k') return Object.freeze({
      kind:tag==='p'?'memberProperty':'kpi', member:lookup(node,'n'), name:lookup(node,'np'),
      ...(tag==='k'?{property:enumValue(node,'p',['v','g','s','t','w','m'])}:{}),
    });
    if (tag!=='t' && tag!=='ms') throw new Error('Invalid XLSX mdx child '+tag);
    const members=Object.freeze(children(node,'n').map(n=>Object.freeze({...lookup(n,'x'),isSet:flag(n,'s')})));
    count(node,'c',members.length);
    if (tag==='ms') return Object.freeze({kind:'set',members,definition:lookup(node,'ns'),
      order:enumValue(node,'o',['u','a','d','aa','ad','na','nd'],'u')});
    const culture=attr(node,'ct');
    return Object.freeze({kind:'tuple', members,
      ...(culture===undefined?{}:{currencyCulture:decodeSpreadsheetText(culture)}),
      ...(attr(node,'si')===undefined?{}:{format:lookup(node,'si')}),
      ...(attr(node,'fi')===undefined?{}:{formatId:index(node,'fi')}),
      ...(attr(node,'bc')===undefined?{}:{background:attr(node,'bc')}),
      ...(attr(node,'fc')===undefined?{}:{foreground:attr(node,'fc')}),
      italic:flag(node,'i'),underline:flag(node,'u'),strike:flag(node,'st'),bold:flag(node,'b'),
    });
  }
  const records=catalog ? children(catalog,'mdx').map((item,id)=>{
    const body=children(item);
    if (body.length!==1) throw new Error('XLSX mdx requires exactly one tuple, set, property or KPI');
    return Object.freeze({index:id,connection:lookup(item,'n'),
      functionType:enumValue(item,'f',['m','v','s','c','r','p','k']),details:details(itemAt(body, 0))});
  }) : [];
  if (catalog) {
    if (!records.length) throw new Error('XLSX mdxMetadata requires at least one record');
    count(catalog,'count',records.length);
  }
  return {
    ...(store?{metadataStrings:Object.freeze(strings)}:{}),
    ...(catalog?{mdxMetadata:Object.freeze(records)}:{}),
  };
}
