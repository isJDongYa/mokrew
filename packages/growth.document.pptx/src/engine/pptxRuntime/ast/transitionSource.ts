import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE as ns, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';

const supported: ReadonlySet<string> = SUPPORTED_PPTX_NAMESPACES;
type Element = { kind: string; name: { namespaceUri: string; localName: string }; children: Element[] };
type Container<T> = { parent: T; node: T; ancestors: T[] };

// A ProcessContent wrapper is not a transition carrier in its own right. Resolve
// the actual source node through the same MCE projection as the slide reader.
// Do not look inside cSld, timing or extLst, and do not claim any inactive branch.
export function wrappedPptxTransition<T extends Element>(root: T): Container<T> | undefined {
  const pml = root.name.namespaceUri;
  if (root.name.localName !== 'sld' || pml !== ns.presentationml && pml !== ns.strictPresentationml) return;
  const candidates = new Map<T, T[]>();
  function visit(children: T[], path: T[], wrapped: boolean) {
    for (const child of children) {
      if (child.kind !== 'element') continue;
      const { namespaceUri, localName } = child.name;
      if (namespaceUri === pml) {
        if (wrapped && localName === 'transition') candidates.set(child, path);
      } else if (namespaceUri === ns.markupCompatibility || !supported.has(namespaceUri)) {
        visit(child.children as T[], [...path, child], wrapped || namespaceUri !== ns.markupCompatibility);
      }
    }
  }
  visit(root.children as T[], [], false);
  if (!candidates.size) return;
  const originals = new WeakMap<Element, T>();
  const children = root.children.filter(c => c.kind === 'element'
    && (c.name.namespaceUri !== pml || c.name.localName === 'transition'));
  const projection = processMarkupCompatibility({ kind: 'document', children: [{ ...root, children } as T & import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement] },
    SUPPORTED_PPTX_NAMESPACES, { onElement(source: T, effective: T) { originals.set(effective, source); } }) as {children: Element[]};
  const selected = projection.children[0]?.children.find((n: Element) => n.kind === 'element'
    && n.name.namespaceUri === pml && n.name.localName === 'transition');
  const node = selected && originals.get(selected);
  const ancestors = node && candidates.get(node);
  if (node && ancestors) return { node, ancestors, parent: ancestors.at(-1)! };
}
