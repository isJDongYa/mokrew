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
import { posix } from 'node:path';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';

type Name = { prefix?: string; namespaceUri: string; localName: string };
type Element = { name: Name; attributes: readonly {name: Name; value: string}[] };
type Relationship = { type: string; id: string };
type Family = 'strict' | 'transitional';
type Role = { family: Family; kind: string; prefix: string };
const roles = new Map<string,Role>();
function pair(kind: string, prefix: string, transitional: string, strict: string) {
  roles.set(transitional, { kind, prefix, family:'transitional' });
  roles.set(strict, { kind, prefix, family:'strict' });
}
pair('word', 'w', ns.wordprocessingml, ns.strictWordprocessingml);
pair('math', 'm', ns.math, ns.strictMath);
pair('relationship-attribute', 'r', ns.relationshipAttributes, ns.strictRelationshipAttributes);
pair('drawing', 'a', ns.drawingml, ns.strictDrawingml);
pair('drawing', 'wp', ns.wordprocessingDrawing, ns.strictWordprocessingDrawing);
pair('drawing', 'pic', ns.picture, ns.strictPicture);
pair('drawing', 'c', ns.chart, ns.strictChart);
pair('drawing', 'lc', ns.lockedCanvas, ns.strictLockedCanvas);
pair('drawing', 'dgm', ns.diagram, 'http://purl.oclc.org/ooxml/drawingml/diagram');
pair('drawing', 'cdr', ns.chartDrawing, 'http://purl.oclc.org/ooxml/drawingml/chartDrawing');

// Inspect projected names only. An inactive Choice, unused xmlns declaration or
// unrelated embedded XML document must not change the owning document's family.
export function wordNamespaceAudit() {
  const hits = new Map<string,Map<string,Name>>();
  const aliases = new Map<string,{part:string; namespace:string; prefix:string}>();
  function visitPart(part: string) {
    const names = hits.get(part) ?? new Map<string,Name>();
    hits.set(part,names);
    const record = (name: Name) => {
      const namespace = name.namespaceUri;
      const role = roles.get(namespace);
      if (!role) return;
      if (!names.has(namespace)) names.set(namespace,name);
      const prefix = name.prefix ?? '';
      if (prefix !== role.prefix) {
        const key = part+'\0'+prefix+'\0'+namespace;
        if (!aliases.has(key)) aliases.set(key,{part,namespace,prefix});
      }
    };
    return (node: Element) => {
      record(node.name);
      for (const attribute of node.attributes) {
        if (attribute.name.namespaceUri && attribute.name.namespaceUri!==ns.xmlns) record(attribute.name);
        if (node.name.localName==='graphicData' && (node.name.namespaceUri===ns.drawingml || node.name.namespaceUri===ns.strictDrawingml)
          && !attribute.name.namespaceUri && attribute.name.localName==='uri') {
          const role = roles.get(attribute.value);
          if (role?.kind==='drawing') record({namespaceUri:attribute.value,localName:'graphicData/@uri',prefix:role.prefix});
        }
      }
    };
  }
  function finish(documentFamily: Family, links: ReadonlyMap<string,readonly Relationship[]> | undefined,
    diagnostics: Array<Record<string,unknown>>) {
    for (const [part,names] of hits) for (const [namespace,name] of names) {
      const role = roles.get(namespace);
      if (!role || role.family===documentFamily) continue;
      const code=role.kind+'-family-mismatch';
      if (!diagnostics.some(d=>d.code===code && d.part===part && d.namespace===namespace))
        diagnostics.push({code,part,name:name.localName,namespace,documentFamily});
    }
    const other=(documentFamily==='strict'?ns.relationshipAttributes:ns.strictRelationshipAttributes)+'/';
    for (const [source,relationships] of links ?? []) {
      for (const {id,type} of relationships) {
        if (!type.startsWith(other) || !source && type===other+'officeDocument') continue;
        const part=source?posix.join(posix.dirname(source),'_rels',posix.basename(source)+'.rels'):'_rels/.rels';
        diagnostics.push({code:'relationship-family-mismatch',part,source,id,type,documentFamily});
      }
    }
    return aliases.size ? {prefixAliases:[...aliases.values()]} : {};
  }
  return {visitPart,finish};
}
