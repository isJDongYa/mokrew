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
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE as ns, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';

const supported: ReadonlySet<string> = SUPPORTED_PPTX_NAMESPACES;
type Element = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Container<T> = { parent: T; node: T; ancestors: T[] };

// A ProcessContent wrapper is not a transition carrier in its own right. Resolve
// the actual source node through the same MCE projection as the slide reader.
// Do not look inside cSld, timing or extLst, and do not claim any inactive branch.
export function wrappedPptxTransition(root: Element): Container<Element> | undefined {
  const pml = root.name.namespaceUri;
  if (root.name.localName !== 'sld' || pml !== ns.presentationml && pml !== ns.strictPresentationml) return;
  const candidates = new Map<Element, Element[]>();
  function visit(children: import('@mokrew/document/opc/ooxml/index').OoxmlXmlNode[], path: Element[], wrapped: boolean) {
    for (const child of children) {
      if (child.kind !== 'element') continue;
      const { namespaceUri, localName } = child.name;
      if (namespaceUri === pml) {
        if (wrapped && localName === 'transition') candidates.set(child, path);
      } else if (namespaceUri === ns.markupCompatibility || !supported.has(namespaceUri)) {
        visit(child.children, [...path, child], wrapped || namespaceUri !== ns.markupCompatibility);
      }
    }
  }
  visit(root.children, [], false);
  if (!candidates.size) return;
  const originals = new WeakMap<Element, Element>();
  const children = root.children.filter(c => c.kind === 'element'
    && (c.name.namespaceUri !== pml || c.name.localName === 'transition'));
  const projection = processMarkupCompatibility({ kind: 'document', children: [{ ...root, children }] },
    SUPPORTED_PPTX_NAMESPACES, { onElement(source, effective) { originals.set(effective, source); } });
  const projectedRoot = projection.children[0];
  if (projectedRoot?.kind !== "element") return;
  const selected = projectedRoot.children.find((n): n is Element => n.kind === 'element'
    && n.name.namespaceUri === pml && n.name.localName === 'transition');
  const node = selected && originals.get(selected);
  const ancestors = node && candidates.get(node);
  const parent = ancestors?.at(-1);
  if (node && ancestors && parent) return { node, ancestors, parent };
  return undefined;
}
