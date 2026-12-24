import type { OoxmlXmlDocument } from './index.js';
import { OOXML_NAMESPACE } from './namespaces.js';
import { processMarkupCompatibility } from './mce.js';
import { ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from './xmlAst.js';

const { markupCompatibility, xmlns } = OOXML_NAMESPACE;

type XmlNode = {
  kind: string;
  children?: XmlNode[];
  attributes?: Array<{ name: { namespaceUri: string }; value: string }>;
};
type XmlDocument = XmlNode & { declaration?: { encoding?: string } };

export function prepareOoxmlSchemaXml(source: XmlDocument, supported: ReadonlySet<string>): string {
  if (source.children?.some(node => node.kind === 'doctype')) {
    throw new Error('Office XML Schema validation does not allow a document type declaration');
  }
  const scopes = new WeakMap<XmlNode, ReadonlyMap<string, string>>();
  const projected: XmlDocument = processMarkupCompatibility(source as OoxmlXmlDocument, supported, {
    ignorePreservation: true,
    validateOrder: true,
    // SpreadsheetML extLst is opaque to MCE even under an XSD profile.
    // Its own extension payload is still checked against the host schema.
    opaqueSpreadsheetExtensions: true,
    onElement(_original: XmlNode, element: XmlNode, namespaces: ReadonlyMap<string, string>) {
      scopes.set(element, namespaces);
    },
  });

  function restoreDeclarations(node: XmlNode, inherited: ReadonlyMap<string, string>): void {
    let scope = inherited;
    const next = scopes.get(node);
    if (next && node.attributes) {
      node.attributes = node.attributes.filter(attribute => attribute.name.namespaceUri !== markupCompatibility);
      // A selected Choice or ProcessContent wrapper may have introduced prefixes used by its children.
      for (const [prefix, uri] of next) {
        if (inherited.get(prefix) !== uri) {
          setOoxmlAttribute(node, ooxmlName(prefix ? 'xmlns' : '', prefix || 'xmlns', xmlns), uri);
        }
      }
      scope = next;
    }
    for (const child of node.children ?? []) restoreDeclarations(child, scope);
  }

  restoreDeclarations(projected, new Map<string, string>());
  if (projected.declaration) projected.declaration.encoding = 'UTF-8';
  return serializeOoxmlXml(projected as OoxmlXmlDocument);
}
