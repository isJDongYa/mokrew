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
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { customXmlNamespaces, type CustomXmlItem } from '../ast/customXml.js';

type Link = { type: string; targetMode: string; resolvedTarget: string };
type Model = {
  specialParts: { customXml: readonly string[] };
  relationshipSets: readonly { sourcePart: string; relationships: readonly Link[] }[];
};
type Node = { name: { namespaceUri: string; localName: string } };
type Source = ReadonlyMap<string, Uint8Array>;

function readRoot(entries: Source, path: string) {
  const document = parseOoxmlXml(readArchiveText(entries,path),path);
  return (childOoxmlElements(document, undefined, undefined) as Node[])[0];
}
const children = (node: Node, ns: string, name: string) => childOoxmlElements(node,ns,name) as Node[];
const attribute = (node: Node, ns: string, name: string) => getOoxmlAttribute(node,ns,name) as string | undefined;
const optional = (node: Node, ns: string, name: string) => {
  const value = attribute(node,ns,name);
  return value === undefined ? {} : { [name]: value };
};

export function customXmlPropertyId(entries: Source, part: string, uri: string) {
  const root = readRoot(entries,part);
  if (!root || root.name.localName !== 'datastoreItem') return;
  if (root.name.namespaceUri === uri+'DataProps') uri += 'DataProps';
  if (root.name.namespaceUri !== uri) return;
  const itemId = attribute(root,uri,'itemID');
  const schemas = children(root,uri,'schemaRefs').flatMap(list => children(list,uri,'schemaRef'))
    .map(ref => attribute(ref,uri,'uri') ?? '');
  return { itemId, schemas };
}

export function readPptxCustomXml(entries: Source, model: Model,
  profile: { conformance: keyof typeof customXmlNamespaces; documentRelationships: string }): CustomXmlItem[] {
  if (!model.specialParts.customXml.length) return [];
  const ns = customXmlNamespaces[profile.conformance];
  const roles = new Set([profile.documentRelationships+'/customXml',
    // A producer characteristic can use the transitional customXml role in
    // a Strict package. Keep that relationship bound to its actual owner.
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml']);
  const grouped = new Map(model.relationshipSets.map(set => [set.sourcePart,set.relationships]));
  const incoming = new Map<string,Set<string>>();
  const customOwners = new Map<string,Set<string>>();
  for (const {sourcePart,relationships} of model.relationshipSets) {
    for (const link of relationships) {
      if (link.targetMode !== 'Internal') continue;
      const target = itemAt(link.resolvedTarget.split(/[?#]/u,1), 0);
      for (const lookup of roles.has(link.type) ? [incoming,customOwners] : [incoming]) {
        let owners = lookup.get(target);
        if (!owners) lookup.set(target,owners = new Set<string>());
        owners.add(sourcePart);
      }
    }
  }
  return model.specialParts.customXml.map(partPath => {
    const links = grouped.get(partPath) ?? [];
    const owners = [...customOwners.get(partPath) ?? []].sort();
    const item: CustomXmlItem = {partPath,owners,role:'data',hasRelationships:links.length > 0};
    if (owners.length !== incoming.get(partPath)?.size) item.retained = true;
    const properties = links.filter(link => link.type === profile.documentRelationships + '/customXmlProps');
    if (properties.length) {
      const [link] = properties;
      if (link && link.targetMode === 'Internal' && properties.length === 1) {
        item.propertiesPart = link.resolvedTarget;
        try {
          const data = customXmlPropertyId(entries,link.resolvedTarget,ns.datastoreItem);
          if (data?.itemId) Object.assign(item,data);
          else item.invalidProperties = true;
        } catch { item.invalidProperties = true }
        if (incoming.get(link.resolvedTarget)?.size !== 1) item.retained = true;
      } else item.invalidProperties = true;
    }
    // Preserve partially understood relationship graphs rather than deleting
    // only the visible node and leaving its private dependencies dangling.
    if (item.invalidProperties || links.length !== properties.length) item.retained = true;
    try {
      const data = readRoot(entries,partPath);
      if (!data) return item;
      const { namespaceUri:uri, localName } = data.name;
      if (uri === ns.schemaLibrary && localName === 'schemaLibrary') {
        item.role = localName;
        item.library = children(data,uri,'schema').map(node => ({
          uri: attribute(node,uri,'uri') ?? '', ...optional(node,uri,'manifestLocation'),
          ...optional(node,uri,'schemaLocation'), ...optional(node,uri,'schemaLanguage'),
        }));
      } else if (uri === ns.additionalCharacteristics && localName === 'additionalCharacteristics') {
        item.role = localName;
        item.characteristics = children(data,uri,'characteristic').map(node => ({
          name: attribute(node,'','name') ?? '', relation: attribute(node,'','relation') ?? '',
          val: attribute(node,'','val') ?? '', ...optional(node,'','vocabulary'),
        }));
      } else if (uri === ns.Sources && localName === 'Sources') item.role = localName;
    } catch { item.retained = true }
    return item;
  });
}
