import type { OoxmlElementSource, OoxmlQualifiedName } from '@mokrew/document/opc/ooxml/index';
import { setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';

type Element = {
  attributes: { name: { namespaceUri: string }; value: string }[];
};

// The caller owns a detached clone. Keep unrelated hyperlinks, external
// images, extension attributes and animation links intact.
export function remapPptxCopiedImages(node: Element, namespace: string, links: ReadonlyMap<string, { id: string }>) {
  const remap = (element: Element) => {
    for (const { name, value } of [...element.attributes]) {
      const link = name.namespaceUri === namespace && links.get(value);
      if (link) setOoxmlAttribute(element as OoxmlElementSource, name as OoxmlQualifiedName, link.id);
    }
  };
  remap(node);
  visitOoxmlElements(node, remap);
}
