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
// ECMA-376 Part 2 §§6.2.2, 7.2.5 and 7.3. ZIP item names encode non-ASCII
// characters, but reserved ASCII escapes are significant in the logical name.
function unsafe(path: string): never {
  throw new Error('Unsafe OPC part name: ' + path);
}

const escapedNonAscii = /(?:%[89a-fA-F][a-fA-F0-9])+/gu;
const invalidLiteral = /[^a-zA-Z0-9._~!$&'()*+,;=:@%\-\u00a0-\ud7ff\uf900-\ufdcf\ufdf0-\uffef\u{10000}-\u{dfffd}\u{e1000}-\u{efffd}]/u;
function logicalSegment(value: string): string {
  if (!value || value.endsWith('.') || /%(?![a-fA-F\d]{2})/u.test(value)) unsafe(value);
  const segment = value.replace(escapedNonAscii, encoded => decodeURIComponent(encoded));
  if (invalidLiteral.test(segment)) unsafe(value);
  for (const char of segment) {
    const point = char.codePointAt(0);
    if (point === undefined || (point & 0xffff) > 0xfffd) unsafe(value);
  }
  for (const match of segment.matchAll(/%([\da-fA-F]{2})/gu)) {
    const octet = Number.parseInt(itemAt(match, 1),16);
    if (octet < 32 || octet === 127 || /[a-zA-Z0-9._~\/\\-]/u.test(String.fromCharCode(octet))) unsafe(value);
  }
  return segment;
}
const foldAscii = (text:string) => text.replace(/[A-Z]/gu, c=>c.toLowerCase());

export function packPartKey(path: string) {
  // A simple ASCII path needs neither percent decoding nor Unicode checks.
  // Route every empty segment, trailing dot or extended character through
  // logicalSegment to retain the original validation and error location.
  if (path && !/[^a-zA-Z0-9._\/-]/u.test(path)
      && !path.startsWith('/') && !path.endsWith('/') && !path.endsWith('.')
      && !path.includes('//') && !path.includes('./')) return path.toLowerCase();
  return foldAscii(path.split('/').map(logicalSegment).join('/'));
}

export const packPiece = /^(.*)\/\[(0|[1-9]\d*)\]\.([lL][aA][sS][tT]\.)?[pP][iI][eE][cC][eE]$/u;
export function packItemKey(path: string) {
  const piece = packPiece.exec(path);
  const prefix = piece ? itemAt(piece, 1) : path;
  const key = prefix.startsWith('[') && foldAscii(prefix)==='[content_types].xml' ? '[content_types].xml' : packPartKey(prefix);
  return piece ? key+foldAscii(path.slice(prefix.length)) : key;
}

// Appending a slash before sorting places every derivable key directly after
// its first existing ancestor, even if "a.bin" sorts between "a" and "a/b".
export function assertPackPartHierarchy(paths: Iterable<string, void, void>) {
  const sorted = Array.from(paths,path=>packItemKey(path)+'/').sort();
  for (let i=1;i<sorted.length;i++) {
    if (itemAt(sorted, i).startsWith(itemAt(sorted, i-1))) throw new Error('Derivable OPC part name: '+itemAt(sorted, i).slice(0,-1));
  }
}

const invalidSuffix = (text:string) => /[\s\\\u0000-\u001f\u007f]|%(?![a-fA-F\d]{2})|#.*#/u.test(text);

export function resolvePackTarget(source:string, target:string) {
  const invalid = ():never => { throw new Error('Unsafe OPC relationship target: '+target); };
  if (/^[a-zA-Z][a-zA-Z\d+.\-]*:/u.test(target)) throw new Error('Internal OPC relationship target cannot be an absolute URI: '+target);
  const suffix = target.search(/[?#]/u);
  const path = suffix<0 ? target : target.slice(0,suffix);
  const rest = target.slice(path.length);
  if (invalidSuffix(rest)) invalid();
  if (!path) return source && target ? source+rest : invalid();
  if (itemAt(path.split('/',1), 0).includes(':') || /(?:^|\/)\.{1,2}$/u.test(path)) invalid();
  const absolute = path[0]==='/';
  const parts = absolute || !source ? [] : source.split('/').slice(0,-1);
  for (const segment of (absolute ? path.slice(1) : path).split('/')) {
    if (segment==='.') continue;
    if (segment==='..') {
      if (!parts.length) invalid();
      parts.pop();
    } else {
      try { logicalSegment(segment); } catch { invalid(); }
      parts.push(segment);
    }
  }
  if (!parts.length) invalid();
  return parts.join('/')+rest;
}

function packageIri(value:string) {
  if (!/^[a-zA-Z][a-zA-Z0-9+.\-]*:/u.test(value) || /^pack:/iu.test(value) || invalidSuffix(value) || /[#<>]/u.test(value)) {
    throw new Error('Invalid OPC package IRI');
  }
  // Parse for syntax only. Resolution never loads a URL.
  new URL(value);
  return value;
}

// §6.3.4 specifies percent-encoding ':' (3A). Some printings use %3c
// in their examples instead. Accept the latter spelling on read only.
export function composePackIri(location:string, part:string) {
  const original=packageIri(itemAt(location.split('#',1), 0));
  if (part && part!=='/') {
    if (!part.startsWith('/')) unsafe(part);
    packPartKey(part.slice(1));
  }
  return 'pack://'+original.replace(/[%?@:,]/gu, c=>encodeURIComponent(c)).replaceAll('/',',')+(part||'/');
}

export function parsePackIri(value:string) {
  const match=/^pack:\/\/([^/?#]+)(\/[^?#]*)?(\?[^#]*)?(#.*)?$/iu.exec(value);
  if (!match || invalidSuffix(value) || /[:@]/u.test(itemAt(match, 1))) throw new Error('Invalid OPC pack IRI');
  const location=packageIri(itemAt(match, 1).replaceAll(',','/').replace(/%([\da-fA-F]{2})/gu,(raw,code: string)=>{
    const byte=Number.parseInt(code,16);
    if (byte===0x3c) return ':';
    return byte<128 ? String.fromCharCode(byte) : raw;
  }));
  const part=match[2]==='/' ? '' : match[2] ?? '';
  if (part) packPartKey(part.slice(1));
  return { location, part, query:match[3]?.slice(1), fragment:match[4]?.slice(1) };
}

export function samePackResource(left:string,right:string) {
  const a=parsePackIri(left), b=parsePackIri(right);
  return new URL(a.location).href===new URL(b.location).href && (!a.part && !b.part ||
    !!a.part && !!b.part && packPartKey(a.part.slice(1))===packPartKey(b.part.slice(1)));
}
