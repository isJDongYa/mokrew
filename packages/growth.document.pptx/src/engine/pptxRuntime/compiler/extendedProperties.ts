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
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, ooxmlName, parseOoxmlXml, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { extendedNamespaces, extendedPropertiesNode, type ExtendedValue } from '../ast/extendedProperties.js';
import { allocateRelationshipId } from '../presentation/editorXmlSupport.js';
import { pptxValueElement } from './customProperties.js';

type Snapshot = {
  dirtyFields: Readonly<Record<string, readonly string[]>>;
  presentation: {
    conformance: keyof typeof extendedNamespaces;
    package: { propertyParts: { extended?: string }; properties: { extended: Record<string, ExtendedValue> } };
  };
};
type Element = ReturnType<typeof pptxValueElement>;

export function writePptxExtendedProperties(entries: Map<string, Uint8Array>, ast: Snapshot) {
  const dirty = ast.dirtyFields[extendedPropertiesNode];
  if (!dirty?.length) return;
  const { conformance, package: pkg } = ast.presentation;
  const uri = extendedNamespaces[conformance];
  const variant = uri.slice(0, uri.lastIndexOf('/') + 1) + 'docPropsVTypes';
  const path = pkg.propertyParts.extended;
  if (!path) throw new Error('Missing PPTX extended properties part path');
  const existing = entries.has(path);
  const text = existing ? readArchiveText(entries, path) : '<Properties xmlns="' + uri + '"/>';
  const part = parseOoxmlXml(text, path);
  const [root] = childOoxmlElements(part, uri, 'Properties') as Element[];
  if (!root) throw new Error('PPTX extended properties owner is invalid');
  for (const key of dirty) {
    const [current] = childOoxmlElements(root, uri, key) as Element[];
    const value = pkg.properties.extended[key];
    if (value === undefined) {
      if (current) root.children.splice(root.children.indexOf(current), 1);
      continue;
    }
    const node = current ?? { kind: 'element', name: ooxmlName(root.name.prefix, key, uri), attributes: [], children: [] };
    if (!current) root.children.push(node);
    if (typeof value === 'object') {
      if (value.type !== 'vector') throw new Error('Cannot create a PPTX signature blob');
      const vector = pptxValueElement(value, variant, 'vt');
      vector.attributes.unshift({ name: ooxmlName('xmlns', 'vt', 'http://www.w3.org/2000/xmlns/'), value: variant });
      node.children = [vector];
    } else node.children = [{ kind: 'text', value: String(value) }];
  }
  if (!existing) {
    const model = parseOoxmlPackageModel(entries, { allowUnnamedCustomProperties: true, packIri: true });
    const links = model.relationshipSets.find(group => !group.sourcePart)?.relationships ?? [];
    const type = conformance === 'strict' ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties'
      : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';
    updateOoxmlRelationships(entries, '', { upsert: [{ id: allocateRelationshipId(links), type, target: '/' + path }] });
    updateOoxmlContentTypes(entries, { overrides: { [path]: 'application/vnd.openxmlformats-officedocument.extended-properties+xml' } });
  }
  writeArchiveText(entries, path, serializeOoxmlXml(part));
}
