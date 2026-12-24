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
import { OOXML_NAMESPACE, childOoxmlElements } from '@mokrew/document/opc/ooxml/index';
type OoxmlElement = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;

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

// A control revision can live deep inside an operator's property tree. A
// wholesale replacement (including a UnicodeMath rewrite) would erase it.
export function hasWordMathRevision(node: OoxmlElement): boolean {
  return elements(node).some(child => wordNamespaces.has(child.name.namespaceUri ?? '')
    && ['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'].includes(child.name.localName)
    || hasWordMathRevision(child));
}

export function isEmptyMathArgument(node: OoxmlElement): boolean {
  if (!argumentsWithPlaceholders.has(node.name.localName)) return false;
  const parts = elements(node);
  return parts.every((child, index) => child.name.namespaceUri === node.name.namespaceUri &&
    ((index === 0 && child.name.localName === 'argPr') || (index === parts.length - 1 && child.name.localName === 'ctrlPr')));
}
