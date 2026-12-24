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
import type { OoxmlElementSource, OoxmlXmlElement as Element } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type Entries = ReadonlyMap<string, Uint8Array>;
type Region = { start: number; end: number; key: string };
const branchNames = new Set(['AlternateContent', 'Choice', 'Fallback']);

const presentation=new Set<string>([OOXML_NAMESPACE.presentationml,OOXML_NAMESPACE.strictPresentationml]);
const shapes=new Set(['sp','cxnSp','grpSp','pic','graphicFrame','spTree']);
const children = (node: OoxmlElementSource) => childOoxmlElements(node);

// A branch can be inside the drawing or wrap the entire drawing. In the
// second case an empty fallback still belongs to the IDs of its sibling
// choices. A reordering must not move a lexical fragment to a different ID.
function identity(node:Element):string {
  const namespace=node.name.namespaceUri;
  if(!presentation.has(namespace) || !shapes.has(node.name.localName)) return '';
  const group=children(node).find(n=>n.name.namespaceUri===namespace && n.name.localName.startsWith('nv'));
  const property=group && children(group).find(n=>n.name.namespaceUri===namespace && n.name.localName==='cNvPr');
  const id=property && getOoxmlAttribute(property,undefined,'id');
  return id ? node.name.localName+'#'+id : '';
}
function branchRegions(source: string, path: string): Region[] {
  const locations = new WeakMap<Element, { start: number; end: number }>();
  const document = parseOoxmlXml(source, path, { locations });
  const regions: Region[] = [];
  function visit(node:Element,parent:string) {
    const {namespaceUri,localName}=node.name;
    const branch=namespaceUri===OOXML_NAMESPACE.markupCompatibility && branchNames.has(localName);
    let owner=identity(node);
    if(branch && localName==='AlternateContent') {
      const ids=children(node).flatMap(choice=>children(choice).map(identity)).filter(Boolean).sort();
      owner=localName+JSON.stringify(ids);
    } else if(branch) {
      owner=localName+JSON.stringify(getOoxmlAttribute(node,undefined,'Requires')??'');
    }
    const scope=owner ? parent+'/'+owner : parent;
    if(branch) {
      const canonical=serializeOoxmlXml({kind:'document',children:[node]});
      const location = locations.get(node);
      if (!location) throw new Error('PPTX compatibility branch has no source location');
      regions.push({...location,key:scope+'\0'+canonical});
    }
    for(const child of children(node)) visit(child,scope);
  }
  for(const node of children(document)) visit(node,'');
  return regions;
}

export function retainPptxCompatibilityBranches(source: Entries, working: Map<string, Uint8Array>): void {
  for (const [part, original] of source) {
    const next = working.get(part);
    if (!next || !part.toLowerCase().endsWith('.xml') || Buffer.compare(original, next) === 0) continue;
    const authored = readArchiveText(source, part);
    if (!authored.includes(OOXML_NAMESPACE.markupCompatibility) || !authored.includes('AlternateContent')) continue;
    const output = readArchiveText(working, part);
    if (!output.includes('AlternateContent')) continue;
    const originals = new Map<string, string | undefined>();
    for (const { key, start, end } of branchRegions(authored, part)) {
      const raw=authored.slice(start,end);
      // Keep the compiler's own fragment for ambiguous siblings.
      if(!originals.has(key)) originals.set(key,raw);
      else if(originals.get(key)!==raw) originals.set(key,undefined);
    }
    let offset = 0;
    const chunks: string[] = [];
    for (const { key, start, end } of branchRegions(output, part)) {
      const raw=originals.get(key);
      // Parent regions precede nested regions. An intact parent carries its original children.
      if (raw === undefined || start < offset || raw === output.slice(start, end)) continue;
      chunks.push(output.slice(offset, start), raw);
      offset = end;
    }
    if (chunks.length) writeArchiveText(working, part, chunks.join('') + output.slice(offset));
  }
}
