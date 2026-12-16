import { PPTX_HANDOUT_EXTENSION } from './printProperties.js';
import { ownedPptxCustomValue } from './customPropertyValue.js';
import { guideSettingsExtension, guideSettingsNamespace } from './guideMetadata.js';
import { pptxIdentityExtension, pptxIdentityNamespace } from './nodeIdentity.js';
import { wrappedPptxTransition } from './transitionSource.js';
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
  drawingCreationId?: string;
  lexical: string; fingerprint: string; boundary: 'preserve' | 'identity' | 'alternate' | 'wrapper';
}>;
const drawing = new Set(['sp', 'grpSp', 'pic', 'graphicFrame', 'cxnSp', 'contentPart']);
const presentation = new Set<string>([ns.presentationml, ns.strictPresentationml]);
const relationships = new Set<string>([ns.relationshipAttributes, ns.strictRelationshipAttributes]);
const reserved = new Set<string>([ns.xmlns, ns.xml, ns.markupCompatibility]);
const understood: ReadonlySet<string> = SUPPORTED_PPTX_NAMESPACES;
const unknown = (name: Name) => name.namespaceUri && !reserved.has(name.namespaceUri)
  && !understood.has(name.namespaceUri);
// Use exactly the predicate used by preserve(attribute) below. When any
// attribute needs a lexical range the parser records the entire opening tag.
export function needsPptxAttributeLocations(node: Pick<Node, 'attributes'>): boolean {
  return node.attributes.some(attribute => unknown(attribute.name));
}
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
  const root = document.children.find(node => node.kind === 'element');
  const transitionPath = root && wrappedPptxTransition(root)?.ancestors;
  let total = 0;
  function walk(nodes: Node[], parent: string, inherited: Readonly<Record<string, string>>, owners: string[], owner?: Node) {
    const ordinals = new Map<string, number>();
    let index = -1;
    for (const node of nodes) {
      if (node.kind !== 'element') continue;
      index++;
      const name = node.name.qualifiedName;
      const drawingId = nativeId(node);
      const shapes = drawingId ? [...owners, drawingId] : owners;
      // Deleting a section or property removes its p:ext or a:ext. Siblings must still
      // match their own extension URI, even if their physical index changes.
      const extensionUri = owner?.name.localName === 'extLst' && node.name.localName === 'ext'
        && (presentation.has(node.name.namespaceUri) || node.name.namespaceUri===ns.drawingml || node.name.namespaceUri===ns.strictDrawingml)
        && owner.name.namespaceUri === node.name.namespaceUri
        ? node.attributes.find(a => a.name.qualifiedName === 'uri')?.value : undefined;
      const ownedProperty = ownedPptxCustomValue(root,owner,node);
      const propertyId = ownedProperty && owner===root && node.attributes.find(a=>a.name.qualifiedName==='pid')?.value;
      const ownerKey = extensionUri ? name + '@' + digest(extensionUri) : propertyId ? name + '@' + propertyId : name;
      const ordinal = ordinals.get(ownerKey) ?? 0;
      ordinals.set(ownerKey, ordinal + 1);
      const path = parent + '/' + ownerKey + (drawingId ? '#' + drawingId : '[' + ordinal + ']');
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
        const creationId = identity && owner?.name.localName === 'ext'
          && (owner.name.namespaceUri === ns.drawingml || owner.name.namespaceUri === ns.strictDrawingml)
          && owner.attributes.some(attr => attr.name.qualifiedName === 'uri'
            && attr.value?.toUpperCase() === '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}')
          ? node.attributes.find(attr => attr.name.qualifiedName === 'id')?.value : undefined;
        const lexical = raw.slice(range.start, range.end);
        emit(Object.freeze({
          kind: attribute ? 'unsupported-attribute' : alternate ? 'inactive-compatibility-branch' : 'unsupported-element',
          partPath, name: key.qualifiedName, namespaceUri: key.namespaceUri, characterStart: range.start,
          characterEnd: range.end, parent: attribute ? path : parent, position, scope,
          shapeIds: Object.freeze([...ids]), relationshipIds: Object.freeze([...links]),
          ...(creationId ? { drawingCreationId: creationId } : {}),
          lexical, fingerprint: digest(attribute ? attribute.value ?? '' : serializeOoxmlXml({ children: [node] })),
          boundary: alternate ? 'alternate' : identity ? 'identity' : !attribute && (ids.size > shapes.length || transitionPath?.includes(node)) ? 'wrapper' : 'preserve',
        }));
      }
      const ownedGuideSettings = node.name.namespaceUri === guideSettingsNamespace && node.name.localName === 'settings'
        && owner?.name.localName === 'ext' && presentation.has(owner.name.namespaceUri)
        && owner.attributes.some(a => a.name.qualifiedName === 'uri' && a.value?.toUpperCase() === guideSettingsExtension);
      // Retired IDs are maintained by the AST across subsequent saves. Keep
      // checking private child nodes and attributes inside this owned record.
      const ownedIdentity = node.name.namespaceUri === pptxIdentityNamespace && node.name.localName === 'retired'
        && owner?.name.localName === 'ext' && presentation.has(owner.name.namespaceUri)
        && owner.attributes.some(a => a.name.qualifiedName === 'uri' && a.value === pptxIdentityExtension);
      const ownedHandoutOrder = node.name.namespaceUri === PPTX_HANDOUT_EXTENSION && node.name.localName === 'order'
        && owner?.name.localName === 'ext' && presentation.has(owner.name.namespaceUri)
        && owner.attributes.some(a => a.name.qualifiedName === 'uri' && a.value === PPTX_HANDOUT_EXTENSION);
      if (alternate || unknown(node.name) && !ownedGuideSettings && !ownedIdentity && !ownedProperty && !ownedHandoutOrder) preserve();
      if (alternate) continue;
      node.attributes.forEach((attribute, i) => { if (unknown(attribute.name)) preserve(attribute, i); });
      walk(node.children, path, scope, shapes, node);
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
