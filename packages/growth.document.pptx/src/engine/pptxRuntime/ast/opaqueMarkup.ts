import { createHash } from 'node:crypto';
import { OOXML_NAMESPACE as ns, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { qualifiedName: string; localName: string; namespaceUri: string };
type Attribute = { name: Name; value?: string };
type Node = { kind: string; name: Name; attributes: Attribute[]; children: Node[] };
type Range = { start: number; end: number };
type AttributeRange = { start: number; valueEnd: number };
export type PptxOpaqueMarkup = Readonly<{
  kind: 'unsupported-element' | 'unsupported-attribute' | 'inactive-compatibility-branch';
  partPath: string; name: string; namespaceUri: string; characterStart: number; characterEnd: number;
  parent: string; position: number; scope: Readonly<Record<string, string>>;
  shapeIds: readonly string[]; relationshipIds: readonly string[];
  lexical: string; fingerprint: string; boundary: 'preserve' | 'identity' | 'alternate' | 'wrapper';
}>;
const drawing = new Set(['sp', 'grpSp', 'pic', 'graphicFrame', 'cxnSp', 'contentPart']);
const presentation = new Set<string>([ns.presentationml, ns.strictPresentationml]);
const relationships = new Set<string>([ns.relationshipAttributes, ns.strictRelationshipAttributes]);
const reserved = new Set<string>([ns.xmlns, ns.xml, ns.markupCompatibility]);
const understood: ReadonlySet<string> = SUPPORTED_PPTX_NAMESPACES;
const unknown = (name: Name) => name.namespaceUri && !reserved.has(name.namespaceUri)
  && !understood.has(name.namespaceUri);
const digest = (value: string) => createHash('sha256').update(value).digest('hex');

function nativeId(node: Node) {
  if (!drawing.has(node.name.localName) || !presentation.has(node.name.namespaceUri)) return;
  const nv = node.children.find(n => n.kind === 'element' && n.name.localName.startsWith('nv') && presentation.has(n.name.namespaceUri));
  return nv?.children.find(n => n.kind === 'element' && n.name.localName === 'cNvPr' && presentation.has(n.name.namespaceUri))
    ?.attributes.find(a => a.name.qualifiedName === 'id')?.value;
}

// Both source capture and the explicit output check use the same lexical
// addresses. Namespace bindings are shared between siblings and immutable.
export function capturePptxOpaqueMarkup(document: { children: Node[] }, raw: string, partPath: string,
  locations: WeakMap<Node, Range>, attributes: WeakMap<Attribute, AttributeRange>, inactive: WeakSet<Node>,
  emit: (record: PptxOpaqueMarkup) => void) {
  const scopes: Readonly<Record<string, string>> = Object.freeze({});
  let total = 0;
  function walk(nodes: Node[], parent: string, inherited: Readonly<Record<string, string>>, owners: string[]) {
    const ordinals = new Map<string, number>();
    let index = -1;
    for (const node of nodes) {
      if (node.kind !== 'element') continue;
      index++;
      const name = node.name.qualifiedName;
      const drawingId = nativeId(node);
      const shapes = drawingId ? [...owners, drawingId] : owners;
      const ordinal = ordinals.get(name) ?? 0;
      ordinals.set(name, ordinal + 1);
      const path = parent + '/' + name + (drawingId ? '#' + drawingId : '[' + ordinal + ']');
      let scope = inherited;
      for (const attr of node.attributes) if (attr.name.namespaceUri === ns.xmlns) {
        const prefix = attr.name.qualifiedName === 'xmlns' ? '' : attr.name.localName;
        if (scope[prefix] !== attr.value) scope = Object.freeze({ ...scope, [prefix]: attr.value ?? '' });
      }
      const alternate = inactive.has(node);
      function preserve(attribute?: Attribute, position = index) {
        const attr = attribute && attributes.get(attribute);
        const range = attr ? { start: attr.start, end: attr.valueEnd + 1 } : locations.get(node);
        if (!range || attribute && !attr) throw new Error('Missing source location for ' + path);
        // Nested private extensions must not amplify a small input indefinitely.
        total += range.end - range.start;
        if (total > Math.max(4_194_304, raw.length * 8)) throw new RangeError('PPTX opaque markup exceeds retention budget in ' + partPath);
        const ids = new Set(shapes), links = new Set<string>();
        if (!attribute) {
          const pending = [node];
          for (const item of pending) {
            const id = nativeId(item);
            if (id) ids.add(id);
            for (const attr of item.attributes) if (relationships.has(attr.name.namespaceUri) && attr.value) links.add(attr.value);
            for (const child of item.children) if (child.kind === 'element') pending.push(child);
          }
        }
        const key = attribute?.name ?? node.name;
        const identity = key.localName === 'creationId' && key.namespaceUri === 'http://schemas.microsoft.com/office/drawing/2014/main';
        const lexical = raw.slice(range.start, range.end);
        emit(Object.freeze({
          kind: attribute ? 'unsupported-attribute' : alternate ? 'inactive-compatibility-branch' : 'unsupported-element',
          partPath, name: key.qualifiedName, namespaceUri: key.namespaceUri, characterStart: range.start,
          characterEnd: range.end, parent: attribute ? path : parent, position, scope,
          shapeIds: Object.freeze([...ids]), relationshipIds: Object.freeze([...links]),
          lexical, fingerprint: digest(attribute ? attribute.value ?? '' : serializeOoxmlXml({ children: [node] })),
          boundary: alternate ? 'alternate' : identity ? 'identity' : ids.size > shapes.length ? 'wrapper' : 'preserve',
        }));
      }
      if (alternate || unknown(node.name)) preserve();
      if (alternate) continue;
      node.attributes.forEach((attribute, i) => { if (unknown(attribute.name)) preserve(attribute, i); });
      walk(node.children, path, scope, shapes);
    }
  }
  walk(document.children, '', scopes, []);
}

export function inactivePptxBranches(inactive: WeakSet<Node>) {
  return (branches: { selected: number | 'fallback' | null }, node: Node) => {
    let choice = 0;
    for (const child of node.children) {
      if (child.kind !== 'element' || child.name.namespaceUri !== ns.markupCompatibility) continue;
      if ((child.name.localName === 'Choice' && branches.selected !== choice++)
        || (child.name.localName === 'Fallback' && branches.selected !== 'fallback')) inactive.add(child);
    }
  };
}

// Registered Office extensions can be rewritten by the feature that owns
// them. Foreign extensions lack such a writer and must stay with the owner.
export function requiresPptxOpaqueOwner(record: PptxOpaqueMarkup) {
  return (record.boundary === 'preserve' || record.boundary === 'wrapper')
    && !record.namespaceUri.startsWith('http://schemas.microsoft.com/office/');
}
