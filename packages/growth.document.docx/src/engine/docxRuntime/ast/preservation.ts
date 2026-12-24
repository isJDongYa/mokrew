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
import { createHash } from 'node:crypto';
import { SUPPORTED_DOCX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import type { DocxPackageView } from './packageView.js';
import type { DocxXmlPart } from './xmlPart.js';

// Inline revisions reuse the source part inventory. Keep the binary handles
// private and hash on explicit inspection, never on ordinary input or open.
const inventory = new WeakMap<object, Pick<ReadonlyMap<string, Uint8Array>,'get'>>();
const payloads = new WeakMap<Uint8Array,string>();
const extensions = new WeakMap<DocxXmlPart,string>();
const known: ReadonlySet<string> = SUPPORTED_DOCX_NAMESPACES;
const hash = (value:string|Uint8Array)=>createHash('sha256').update(value).digest('hex');
export function bindPartInventory<T extends DocxPackageView>(ast:T,entries:Pick<ReadonlyMap<string,Uint8Array>,'get'>):T {
  inventory.set(ast.source.parts, entries);
  return ast;
}

type XmlNode = {kind:string; name?:{namespaceUri:string}; attributes?:{name:{namespaceUri:string}}[]; children?:XmlNode[]};
function opaque(part:DocxXmlPart) {
  const cached=extensions.get(part);
  if(cached!==undefined)return cached;
  const items:unknown[]=[];
  function visit(node:XmlNode) {
    if(node.kind==='element' && node.name && !known.has(node.name.namespaceUri)) {
      items.push(node);
      return;
    }
    for(const attr of node.attributes??[]) {
      const uri=attr.name.namespaceUri;
      if(uri && uri!=='http://www.w3.org/2000/xmlns/' && !known.has(uri)) items.push([node.name,attr]);
    }
    for(const child of node.children??[])visit(child);
  }
  visit(part.tree);
  const result=items.length?hash(JSON.stringify(items,(key,v:unknown)=>key==='sourceSpan'?undefined:v)):'';
  extensions.set(part,result);
  return result;
}

export function preservationDigest(ast:DocxPackageView,signal?:AbortSignal) {
  const values:[string,string][]=[];
  const inventorySource=inventory.get(ast.source.parts);
  for(const part of ast.xmlParts) {
    signal?.throwIfAborted();
    const digest=opaque(part);
    if(digest)values.push([part.path,digest]);
  }
  for(const part of ast.source.parts) {
    if(part.representation==='xml-ast')continue;
    signal?.throwIfAborted();
    const bytes=inventorySource?.get(part.path);
    if(!bytes)continue;
    const digest=payloads.get(bytes)??hash(bytes);
    payloads.set(bytes,digest);
    values.push([part.path,digest]);
  }
  values.sort(([a],[b])=>a<b?-1:a>b?1:0);
  return hash(JSON.stringify(values));
}

type Relation = {id:string;type:string;target:string;targetMode:string;resolvedTarget:string};
export function packageDependencies(ast:DocxPackageView,offset:number,limit:number,signal?:AbortSignal) {
  const present=new Set(ast.source.parts.map(p=>p.path));
  const items: { automaticRefresh: boolean; path?: string; part: string; id: string; type: string | undefined;
    target: string; external: boolean; status: string }[]=[];
  let total=0;
  for(const set of ast.container?.relationshipSets??[]) {
    for(const r of set.relationships as readonly Relation[]) {
      signal?.throwIfAborted();
      const type=r.type.split('/').at(-1);
      const external=r.targetMode==='External';
      if(!external && !['oleObject','package','subDocument','aFChunk','image','audio','video'].includes(type??'')) continue;
      const index=total++;
      if(index<offset||items.length>=limit)continue;
      const path=external ? undefined : r.resolvedTarget.split(/[?#]/u,1)[0];
      const available=path!==undefined && present.has(path);
      items.push({part:set.sourcePart,id:r.id,type,target:r.target,external,
        status:external?'not-fetched':available?'embedded':'missing',
        ...(available?{path}:{}), automaticRefresh:false});
    }
  }
  return {offset,total,items,nextOffset:offset+items.length<total?offset+items.length:undefined};
}
