import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

export type Node = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;

// Keep the in-scope bindings when an extension is validated as a separate fragment.
export function standalone(node: Node, parents: Node[]) {
  const declarations = new Map<string, Node['attributes'][number]>();
  for (const element of [...parents, node]) for (const attr of element.attributes) {
    if (attr.name.namespaceUri === ns.xmlns) declarations.set(attr.name.qualifiedName, attr);
  }
  const attributes = [...declarations.values(), ...node.attributes.filter(a => a.name.namespaceUri !== ns.xmlns)];
  return Buffer.from(serializeOoxmlXml({ kind: 'document', children: [{ ...node, attributes }] }));
}
