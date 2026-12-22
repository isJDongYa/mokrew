import type { OoxmlElementSource, OoxmlQualifiedName, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { ooxmlName, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { findParent, removeNode } from './editorXmlSupport.js';

type Attribute = { name: { namespaceUri: string }; value: string };
type Element = { attributes: Attribute[]; name: { localName: string } };

// Keep external links, but never pull another slide into a fragment just
// because it is the target of a navigation action.
export function removeImportedLinks(document: unknown, ids: Set<string>, slideIds: Set<string>, namespace: string) {
  const remove: Element[] = [];
  visitOoxmlElements(document as OoxmlElementSource, (node: Element) => {
    const omitted = node.attributes.filter(({ name, value }) => name.namespaceUri === namespace && ids.has(value));
    if (!omitted.length) return;
    if (['hlinkClick', 'hlinkHover', 'hlinkMouseOver'].includes(node.name.localName)) {
      if (!omitted.some(({ value }) => slideIds.has(value))) {
        remove.push(node);
        return;
      }
      setOoxmlAttribute(node, ooxmlName('', 'action', ''), 'ppaction://hlinksldjump');
    }
    for (const { name } of omitted) setOoxmlAttribute(node as OoxmlElementSource, name as OoxmlQualifiedName, undefined);
  });
  for (const node of remove) {
    const parent = findParent(document as OoxmlXmlNode, node);
    if (parent) removeNode(parent, node as OoxmlXmlNode);
  }
}
