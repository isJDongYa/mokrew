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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { setNativeParagraphId } from './wordAttributeNames.js';
import { nativeWordIdValue } from '@mokrew/docx-shared/positions';
import { OOXML_NAMESPACE, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { AsyncLocalStorage } from 'node:async_hooks';
import { createHash, randomBytes } from 'node:crypto';
import type { DocxXmlPart } from '../../ast/xmlPart.js';

type Tree = { kind:string; value?:string; attributes?:readonly {name:{localName:string};value:string}[]; children?:readonly Tree[] };
type Snapshot = { mainPart: DocxXmlPart; xmlParts: readonly DocxXmlPart[] };
type Scope = { source:Snapshot; kind:string; used?:Set<string>; seed?:Buffer; serial:number };
const current=new AsyncLocalStorage<Scope>();
const byPart=new WeakMap<DocxXmlPart,{reserved:readonly string[]; fingerprint:string}>();

function hexId(value:string) {
  return value.toUpperCase().replace(/[{}-]/gu,'');
}

// Native IDs live in multiple vocabularies. Reserve both the lexical value
// and the binary representation of decimal drawing / durable IDs.
function identifiers(part:DocxXmlPart) {
  const prior=byPart.get(part);
  if(prior)return prior;
  const ids=new Set<string>();
  const content=createHash('sha256');
  const visit=(node:Tree)=>{
    if (node.kind==='text' && node.value?.trim()) content.update(node.value);
    if (node.kind==='element') {
      for (const {name,value} of node.attributes ?? []) {
        if (!/id$|^name$/iu.test(name.localName))continue;
        const key=hexId(value);
        if (/^[0-9A-F]{6,32}$/u.test(key))ids.add(key);
        if (/^-?\d{1,10}$/u.test(value)) {
          const decimal=(Number(value)>>>0).toString(16).toUpperCase();
          ids.add(decimal.padStart(8,'0'));
          ids.add(decimal.padStart(6,'0'));
        }
      }
    }
    for (const child of node.children ?? []) visit(child);
  };
  visit(part.tree);
  const values={reserved:[...ids],fingerprint:content.digest('hex')};
  byPart.set(part,values);
  return values;
}

// Editing uses only snapshot-local facts. Unrelated sessions, failed drafts,
// queries and previews cannot advance this allocator. Do not use for session
// authentication, encryption keys or entropy.
export function withWordIdentifiers<T>(source:Snapshot,kind:string,run:()=>T):T {
  return current.run({source,kind,serial:0},run);
}

export function nextDocumentIdentifierBytes(size:number):Buffer {
  if (![3,4,16].includes(size))throw new RangeError('Unsupported Word identifier size');
  const scope=current.getStore();
  if (!scope) {
    const fresh=randomBytes(size);
    if (size === 4) fresh.writeUInt32BE(nativeWordIdValue(fresh.readUInt32BE()));
    return fresh;
  }
  if (!scope.used || !scope.seed) {
    scope.used=new Set(scope.source.xmlParts.flatMap(part=>identifiers(part).reserved));
    scope.seed=createHash('sha256').update(JSON.stringify([
      'docx-id-v1', scope.source.mainPart.path, identifiers(scope.source.mainPart).fingerprint, scope.kind, [...scope.used].sort(),
    ])).digest();
  }
  for (let attempt=0;attempt<1024;attempt++) {
    const bytes=createHash('sha256').update(scope.seed).update(String(++scope.serial)).digest().subarray(0,size);
    if (size === 4) bytes.writeUInt32BE(nativeWordIdValue(bytes.readUInt32BE()));
    if(size===16) {
      bytes[6]=(itemAt(bytes, 6) & 0x0f) | 0x40;
      bytes[8]=(itemAt(bytes, 8) & 0x3f) | 0x80;
    }
    const id=bytes.toString('hex').toUpperCase();
    if (scope.used.has(id)||/^0+$/u.test(id))continue;
    scope.used.add(id);
    return bytes;
  }
  throw new Error('Unable to reserve a unique DOCX identifier');
}

export function nextDocumentParagraphId(): string {
  return 'word:para:' + nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
}

// A cloned text owner starts a distinct version history. Unstamped rows
// need only their private row key. Paragraphs require a fresh address.
export function reidentifyWordText(node:OoxmlXmlElement) {
  const paragraph = node.name.localName === 'p';
  if (paragraph) setOoxmlAttribute(node, ooxmlName('mkid','id',OOXML_NAMESPACE.mokrewWordIdentifiers), undefined);
  if (paragraph || getOoxmlAttribute(node,OOXML_NAMESPACE.word2010,'paraId')) {
    setNativeParagraphId(node, nextDocumentIdentifierBytes(4).toString('hex').toUpperCase());
  }
  setOoxmlAttribute(node, ooxmlName('w14','textId',OOXML_NAMESPACE.word2010), undefined);
}

export function nextDocumentGuid():string {
  const hex=nextDocumentIdentifierBytes(16).toString('hex').toUpperCase();
  return '{'+[hex.slice(0,8),hex.slice(8,12),hex.slice(12,16),hex.slice(16,20),hex.slice(20)].join('-')+'}';
}
