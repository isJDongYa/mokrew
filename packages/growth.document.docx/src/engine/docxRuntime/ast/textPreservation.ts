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
import { retainedOoxmlReferences } from '@mokrew/document/opc/ooxml/relationships';
import { createHash } from 'node:crypto';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { labelProjection } from './labelPreservation.js';
import { preservedDocxText } from './nativeReferences.js';
import type { DocxXmlPart } from './xmlPart.js';

type Link = {id:string;type:string;target:string;targetMode:string;resolvedTarget:string};
type Package = {
  relationshipSets:readonly {sourcePart:string;relationships:readonly Link[]}[];
  parts:readonly {path:string;contentType?:string}[];
};
type Reader = Pick<ReadonlyMap<string,Uint8Array>,'get'>;
type Fingerprint = Readonly<{part:string;digest:string;targets:readonly string[];
  ink:readonly Readonly<{path:string;drawingId:string}>[]}>;
type Verification = {kind:'compiled'; encode:(part:DocxXmlPart)=>Uint8Array}
  | {kind:'ink'; drawingId:string; changedParts:readonly string[]};

// The native ink writer creates an immutable part per edit. Its approval is
// local to the protected source and cannot transfer to another XML tree.
const editedInk=new WeakMap<DocxXmlPart,WeakSet<Fingerprint>>();
type Protected = {sourceTextMarkup?:readonly Fingerprint[];xmlParts:readonly DocxXmlPart[]};

// Keep the source reader out of the AST. Opening an unrelated story must not
// decompress a vendor payload just to establish its original relationship.
const originals = new WeakMap<Fingerprint,Reader>();

function fingerprint(part:DocxXmlPart, model:Package) {
  const items = preservedDocxText(part);
  if (!items.length) return;
  const references = new Set<string>();
  const alternatives = new Set(items.map(item=>item.node).filter(node=>
    node.name?.namespaceUri===ns.markupCompatibility && node.name.localName==='AlternateContent'));
  const inkAttributes = new WeakMap<object,string>();
  const inkIds = new Map<string,string>();
  const projection = alternatives.size ? labelProjection(part,alternatives,inkAttributes) : undefined;
  // Keep the order and multiplicity of the markup, even when two occurrences
  // point to the same local relationship. Source offsets can change on edit.
  const xml = JSON.stringify(items,(key,value:unknown)=>{
    if (key==='sourceSpan') return;
    if (!value || typeof value!=='object') return value;
    const uri = 'name' in value && value.name && typeof value.name==='object' && 'namespaceUri' in value.name
      ? value.name.namespaceUri : undefined;
    if ((uri===ns.relationshipAttributes || uri===ns.strictRelationshipAttributes)
      && 'value' in value && typeof value.value==='string') {
      const drawingId=projection && inkAttributes.get(value);
      if (drawingId && !references.has(value.value)) inkIds.set(value.value,drawingId);
      else inkIds.delete(value.value);
      references.add(value.value);
    }
    return projection?.get(value) ?? value;
  });
  const {bindings,targets}=retainedOoxmlReferences(model.relationshipSets,part.path,references,
    name=>model.parts.find(item=>item.path===name)?.contentType);
  const digest=createHash('sha256').update(xml).update(JSON.stringify(bindings)).digest('hex');
  const ink=bindings.flatMap(([owner,id,type,mode,,path,contentType])=>{
    const drawingId=owner===part.path && id && inkIds.get(id);
    if (!drawingId || !path || mode!=='Internal' || contentType!=='application/inkml+xml' ||
        (type!==ns.relationshipAttributes+'/customXml' && type!==ns.strictRelationshipAttributes+'/customXml')) return [];
    if (model.relationshipSets.some(set=>set.relationships.some(link=>link.targetMode==='Internal' &&
        link.resolvedTarget.split(/[?#]/u,1)[0]===path && (set.sourcePart!==owner||id!==link.id)))) return [];
    return [Object.freeze({path,drawingId})];
  });
  return Object.freeze({part:part.path,digest,targets,ink:Object.freeze(ink)});
}

// A newly independent story may share a frozen XML tree with its source,
// but has its own part name and local relationships. Bind each protected
// owner once, without resampling earlier owners or mutating undo snapshots.
export function retainTextMarkup(parts:Iterable<DocxXmlPart, void, void>, model:Package, entries:Reader,
    previous?:readonly Fingerprint[]) {
  const known = previous?.length ? new Set(previous.map(item=>item.part)) : undefined;
  let additions:Fingerprint[]|undefined;
  for (const part of parts) {
    if (known?.has(part.path)) continue;
    const item = fingerprint(part,model);
    if (!item) continue;
    originals.set(item,entries);
    (additions??=[]).push(item);
  }
  if (!additions && previous) return previous;
  return Object.freeze([...(previous??[]),...(additions??[])]);
}

function lost(part:string):never {
  throw Object.assign(new Error('无法保留未识别的文字扩展及其关联内容，操作已取消。'+part),
    {code:'docx-text-extension-loss',part});
}

// Validate the draft before commit and the actual encoded parts before ZIP
// output. The original relationship can survive even after its owner is gone.
export function assertTextMarkup(ast:Protected, model:Package, entries:Reader, check?:Verification) {
  const compiled=check?.kind==='compiled';
  const baseline = ast.sourceTextMarkup;
  if (!baseline?.length) return;
  for (const item of baseline) {
    const {part,digest,targets} = item;
    const source = originals.get(item);
    const bytes = compiled && entries.get(part);
    const current = compiled
      ? bytes && {path:part,tree:parseOoxmlXml(decodeOoxmlXmlSource(bytes),part),modified:true}
      : ast.xmlParts.find(item=>item.path===part);
    if (!source || !current || fingerprint(current,model)?.digest!==digest) lost(part);
    for (const path of targets) {
      const target=ast.xmlParts.find(item=>item.path===path);
      if (target?.modified) {
        const active=item.ink.find(link=>link.path===path);
        if (!active) lost(path);
        if (check?.kind==='ink' && active.drawingId===check.drawingId && check.changedParts.includes(path)) {
          const allowed=editedInk.get(target)??new WeakSet<Fingerprint>();
          allowed.add(item);
          editedInk.set(target,allowed);
        }
        if (!editedInk.get(target)?.has(item)) lost(path);
        if (compiled) {
          const output=entries.get(path);
          if (!output || !Buffer.from(check.encode(target)).equals(output)) lost(path);
        }
        continue;
      }
      if (source===entries) continue;
      const before = source.get(path), after = entries.get(path);
      if (before!==after && (!before || !after || !Buffer.from(before).equals(after))) lost(path);
    }
  }
}
