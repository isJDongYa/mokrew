import { OOXML_NAMESPACE, childOoxmlElements } from '@mokrew/document/opc/ooxml/index';
type OoxmlElement = { name: { namespaceUri?: string; localName: string }; children: unknown[] };

const mathNamespaces = new Set<string>([OOXML_NAMESPACE.math, OOXML_NAMESPACE.strictMath]);
const wordNamespaces = new Set<string>([OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml]);
const elements = (node: OoxmlElement): OoxmlElement[] => childOoxmlElements(node, undefined, undefined);
const argumentsWithPlaceholders = new Set(['num', 'den', 'deg', 'e', 'sub', 'sup', 'lim', 'fName']);

export function isWordMathRoot(node: OoxmlElement): boolean {
  return mathNamespaces.has(node.name.namespaceUri ?? '') && ['oMath', 'oMathPara'].includes(node.name.localName);
}

export function wordMathRoots(paragraph: OoxmlElement): OoxmlElement[] {
  const roots: OoxmlElement[] = [];
  const collect = (parent: OoxmlElement): void => {
    for (const node of elements(parent)) {
      if (isWordMathRoot(node)) roots.push(node);
      else if (node.name.localName !== 'p' || !wordNamespaces.has(node.name.namespaceUri ?? '')) collect(node);
    }
  };
  collect(paragraph);
  return roots;
}

export function isEmptyMathArgument(node: OoxmlElement): boolean {
  return argumentsWithPlaceholders.has(node.name.localName)
    && elements(node).every(child => child.name.namespaceUri === node.name.namespaceUri && child.name.localName === 'argPr');
}
