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
import { childOoxmlElements, decodeOoxmlXmlSource, parseOoxmlXml, serializeOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { customXmlNamespaces } from '../ast/customXml.js';
import { customXmlPropertyId } from '../parser/customXml.js';

type Model = {
  specialParts: { customXml: readonly unknown[] };
  relationshipSets: readonly { sourcePart: string; relationships: readonly {
    type: string; targetMode: string; resolvedTarget: string;
  }[] }[];
};

// These constraints span part boundaries. A well-formed application/xml
// payload is not sufficient for a customXmlProps relationship.
export function inspectPptxDataStores(entries: ReadonlyMap<string,Uint8Array>, model: Model,
  family: keyof typeof customXmlNamespaces, target: string | undefined,
  emit: (issue: { part: string; code: string; xpath: string; detail: string }) => void) {
  const ns = customXmlNamespaces[family];
  const relationship = (family === 'strict' ? 'http://purl.oclc.org/ooxml/officeDocument'
    : 'http://schemas.openxmlformats.org/officeDocument/2006') + '/relationships/customXmlProps';
  const owners = new Set(model.specialParts.customXml);
  const identifiers = new Map<string, string>();
  const seen = new Set<string>();
  for (const group of model.relationshipSets) {
    const properties = group.relationships.filter(link => link.type === relationship && link.targetMode === 'Internal');
    for (const { resolvedTarget: part } of properties) {
      if (!entries.has(part)) continue;
      const selected = !target || part === target;
      if (selected && (!owners.has(group.sourcePart) || properties.length !== 1 || seen.has(part))) {
        emit({part,code:'custom-xml-owner',xpath:'/*',detail:'Expected one data store owner for this properties part'});
      }
      seen.add(part);
      let data: { itemId: string | undefined; schemas: string[] } | undefined;
      try { data = customXmlPropertyId(entries,part,ns.datastoreItem) }
      catch { /* Malformed XML is diagnosed by the part validator. */ }
      if (!data) {
        if (selected) emit({part,code:'custom-xml-root',xpath:'/*',detail:'Expected datastoreItem in '+ns.datastoreItem});
        continue;
      }
      const id = data.itemId?.toLowerCase();
      if (!id) continue;
      const other = identifiers.get(id);
      if (other && other !== part) {
        if (selected) emit({part,code:'custom-xml-duplicate',xpath:'/*/@itemID',detail:'Duplicate data store ID also in '+other});
        if (target === other) emit({part:other,code:'custom-xml-duplicate',xpath:'/*/@itemID',detail:'Duplicate data store ID also in '+part});
      } else identifiers.set(id,part);
    }
  }
}

// ECMA-376 Part 1 §15.2.6 and Part 4 §13.2.6 specify customXmlDataProps.
// Both published XSDs declare customXml instead. Project the former spelling
// only for the validator, and never rewrite the producer's namespace on save.
export function customXmlSchemaInput(entries: ReadonlyMap<string,Uint8Array>,
  parts: readonly {path:string;contentType?:string}[],family:keyof typeof customXmlNamespaces) {
  const uri = customXmlNamespaces[family].datastoreItem;
  const alias = uri+'DataProps';
  let projected: Map<string,Uint8Array> | undefined;
  const aliases:string[]=[];
  for (const {path,contentType} of parts) {
    if (contentType!=='application/vnd.openxmlformats-officedocument.customXmlProperties+xml') continue;
    const bytes=entries.get(path);
    if (!bytes) continue;
    try {
      const doc=parseOoxmlXml(decodeOoxmlXmlSource(bytes),path);
      if (!childOoxmlElements(doc,alias,'datastoreItem').length) continue;
      visitOoxmlElements(doc,(element:{ attributes: {name:{qualifiedName:string}; value:string}[] })=>{
        for (const attr of element.attributes) {
          if (attr.value===alias && (attr.name.qualifiedName==='xmlns' || attr.name.qualifiedName.startsWith('xmlns:'))) {
            attr.value=uri;
          }
        }
      });
      projected ??= new Map(entries);
      projected.set(path,Buffer.from(serializeOoxmlXml(doc)));
      aliases.push(path);
    } catch { /* Preserve the original parse failure for the part validator. */ }
  }
  return { entries:projected ?? entries, aliases };
}
