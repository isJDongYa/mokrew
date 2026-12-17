import { childOoxmlElements, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';

type Element = ReturnType<typeof childOoxmlElements>[number];

// Office 2013 also uses w15:dataBinding with the regular WML attributes.
// Keep the original node so a binding edit retains its authored namespace.
export function wordControlBinding(properties: Element | undefined): Element | undefined {
  if (!properties) return;
  const bindings: Element[] = childOoxmlElements(properties, undefined, 'dataBinding');
  return bindings.find(node => node.name.namespaceUri === OOXML_NAMESPACE.wordprocessingml
    || node.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml)
    ?? bindings.find(node => node.name.namespaceUri === OOXML_NAMESPACE.word2012);
}
