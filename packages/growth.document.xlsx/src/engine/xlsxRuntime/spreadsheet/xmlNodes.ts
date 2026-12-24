import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
export type ElementNode = OoxmlXmlElement;
export type XmlNode = OoxmlXmlNode;

export function documentElement(tree:{children:XmlNode[]}):ElementNode{
  const root = tree.children.find(x => x.kind === 'element');
  if (!root) throw new Error('Missing document element');
  return root;
}
