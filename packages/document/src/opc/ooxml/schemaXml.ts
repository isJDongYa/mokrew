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
import type { OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlParent } from './types.js';
import { OOXML_NAMESPACE } from './namespaces.js';
import { processMarkupCompatibility } from './mce.js';
import { ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from './xmlAst.js';

const { markupCompatibility, xmlns } = OOXML_NAMESPACE;

export function prepareOoxmlSchemaXml(source: OoxmlXmlDocument, supported: ReadonlySet<string>): string {
  if (source.children.some(node => node.kind === 'doctype')) {
    throw new Error('Office XML Schema validation does not allow a document type declaration');
  }
  const scopes = new WeakMap<OoxmlXmlElement, ReadonlyMap<string, string>>();
  const projected = processMarkupCompatibility(source, supported, {
    ignorePreservation: true,
    validateOrder: true,
    // SpreadsheetML extLst is opaque to MCE even under an XSD profile.
    // Its own extension payload is still checked against the host schema.
    opaqueSpreadsheetExtensions: true,
    onElement(_original, element, namespaces) {
      scopes.set(element, namespaces);
    },
  });

  function restoreDeclarations(node: OoxmlXmlParent, inherited: ReadonlyMap<string, string>): void {
    let scope = inherited;
    const next = node.kind === 'element' ? scopes.get(node) : undefined;
    if (node.kind === 'element' && next) {
      node.attributes = node.attributes.filter(attribute => attribute.name.namespaceUri !== markupCompatibility);
      // A selected Choice or ProcessContent wrapper may have introduced prefixes used by its children.
      for (const [prefix, uri] of next) {
        if (inherited.get(prefix) !== uri) {
          setOoxmlAttribute(node, ooxmlName(prefix ? 'xmlns' : '', prefix || 'xmlns', xmlns), uri);
        }
      }
      scope = next;
    }
    for (const child of node.children) if (child.kind === 'element') restoreDeclarations(child, scope);
  }

  restoreDeclarations(projected, new Map<string, string>());
  if (projected.declaration) projected.declaration = { ...projected.declaration, encoding: 'UTF-8' };
  return serializeOoxmlXml(projected);
}
