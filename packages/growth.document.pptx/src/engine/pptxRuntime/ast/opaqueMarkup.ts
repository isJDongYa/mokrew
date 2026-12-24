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
import { readOnlyRecommendation } from './readOnlyRecommendation.js';
import type { OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { modelPerspectiveLens, pairedModelBranch } from './slideAlternatives.js';
import { unregisteredDrawingPayloads } from './drawingExtensionPayload.js';
import { PPTX_HANDOUT_EXTENSION } from './printProperties.js';
import { ownedDesignMetadata } from './designMetadata.js';
import { ownedPptxCustomValue } from './customPropertyValue.js';
import { guideSettingsExtension, guideSettingsNamespace } from './guideMetadata.js';
import { pptxIdentityExtension, pptxIdentityNamespace } from './nodeIdentity.js';
import { wrappedPptxTransition } from './transitionSource.js';
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { OOXML_NAMESPACE as ns, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { qualifiedName: string; localName: string; namespaceUri: string };
export type MarkupAttribute = { name: Name; value?: string };
type Node = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Range = { start: number; end: number };
export type AttributeRange = { start: number; valueStart: number; valueEnd: number };
export type PptxMarkupSite = Readonly<{ nativeWriter?: true; previewShapeId?: string }>;
export type PptxOpaqueMarkup = PptxMarkupSite & Readonly<{
  kind: 'unsupported-element' | 'unsupported-attribute' | 'inactive-compatibility-branch';
  partPath: string; name: string; namespaceUri: string; characterStart: number; characterEnd: number;
  parent: string; position: number; scope: Readonly<Record<string, string>>;
  shapeIds: readonly string[]; relationshipIds: readonly string[];
  drawingCreationId?: string;
  modelFrameId?: string; modelSourceIds?: readonly string[];
  camera?: Readonly<{ start: number; end: number; fov: string; remainder: string }>;
  lexical: string; fingerprint: string; boundary: 'preserve' | 'identity' | 'alternate' | 'wrapper';
}>;
const drawing = new Set(['sp', 'grpSp', 'pic', 'graphicFrame', 'cxnSp', 'contentPart']);
const presentation = new Set<string>([ns.presentationml, ns.strictPresentationml]);
const relationships = new Set<string>([ns.relationshipAttributes, ns.strictRelationshipAttributes]);
const reserved = new Set<string>([ns.xmlns, ns.xml, ns.markupCompatibility]);
const understood: ReadonlySet<string> = SUPPORTED_PPTX_NAMESPACES;
const unknown = (name: Name) => name.namespaceUri && !reserved.has(name.namespaceUri)
  && !understood.has(name.namespaceUri);
// Preserve the value span of a model lens separately. A retained branch
// can accept a camera edit without reserializing any unknown siblings.
export function needsPptxAttributeLocations(node: Pick<Node, 'name' | 'attributes'>): boolean {
  return node.name.localName === 'perspective' || node.attributes.some(attribute => unknown(attribute.name));
}
const digest = (value: string) => createHash('sha256').update(value).digest('hex');

function nativeId(node: Node) {
  if (!drawing.has(node.name.localName) || !presentation.has(node.name.namespaceUri)) return;
  const nv = node.children.find((n): n is Node => n.kind === 'element' && n.name.localName.startsWith('nv') && presentation.has(n.name.namespaceUri));
  return nv?.children.find((n): n is Node => n.kind === 'element' && n.name.localName === 'cNvPr' && presentation.has(n.name.namespaceUri))
    ?.attributes.find(a => a.name.qualifiedName === 'id')?.value;
}

// Both source capture and the explicit output check use the same lexical
// addresses. Namespace bindings are shared between siblings and immutable.
export function capturePptxOpaqueMarkup(document: { children: OoxmlXmlNode[] }, raw: string, partPath: string,
  locations: WeakMap<Node, Range>, attributes: WeakMap<MarkupAttribute, AttributeRange>, inactive: WeakSet<Node>,
  emit: (record: PptxOpaqueMarkup) => void, site?: (node: object) => PptxMarkupSite | undefined) {
  const scopes: Readonly<Record<string, string>> = Object.freeze({});
  const root = document.children.find(node => node.kind === 'element');
  const advice = root && presentation.has(root.name.namespaceUri)
    ? readOnlyRecommendation(root, root.name.namespaceUri) : undefined;
  const editableAdvice = advice?.conflict ? undefined : advice?.node;
  const transitionPath = root && wrappedPptxTransition(root)?.ancestors;
  const unregistered = new WeakSet<object>();
  const design = new WeakSet<object>();
  let total = 0;
  function walk(nodes: OoxmlXmlNode[], parent: string, inherited: Readonly<Record<string, string>>, owners: string[], owner?: Node, drawing?: Node) {
    const ordinals = new Map<string, number>();
    let index = -1;
    for (const childNode of nodes) {
      if (childNode.kind !== 'element') continue;
      const node = childNode;
      index++;
      const name = node.name.qualifiedName;
      const drawingId = nativeId(node);
      const shape = drawingId ? node : drawing;
      const declaration = node.name.localName === 'sldId' && presentation.has(node.name.namespaceUri);
      if (declaration || drawingId) {
        for (const item of ownedDesignMetadata(node,declaration)) if (item) design.add(item);
      }
      if (shape && owner && node.name.localName === 'extLst')
        for (const payload of unregisteredDrawingPayloads(shape, owner, node)) unregistered.add(payload);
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
      function preserve(attribute?: MarkupAttribute, position = index) {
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
        const binding = site?.(attribute ?? node);
        let modelOwner: { modelFrameId: string; previewShapeId: string } | undefined;
        let camera: PptxOpaqueMarkup['camera'];
        const pair = alternate && owner ? pairedModelBranch(owner) : undefined;
        const modelSourceIds = pair?.choice === node && nativeId(pair.frame) && nativeId(pair.picture)
          ? pair.model.attributes.filter(({name}) => relationships.has(name.namespaceUri) &&
            (name.localName === 'embed' || name.localName === 'link')).map(attribute => attribute.value)
          : undefined;
        if (pair?.choice === node && (!site || binding?.previewShapeId)) {
          const modelFrameId = nativeId(pair.frame), previewShapeId = nativeId(pair.picture);
          if (modelFrameId && previewShapeId) modelOwner = { modelFrameId, previewShapeId };
          const lens = modelPerspectiveLens(pair.model);
          const field = lens?.attributes.find(item => item.name.qualifiedName === 'fov');
          const span = field && attributes.get(field);
          if (field && span && /^\d+$/u.test(field.value)) {
            const remainder = digest(JSON.stringify(node, (_, item: unknown) => item === field ? null : item));
            camera = Object.freeze({ start: span.valueStart - range.start, end: span.valueEnd - range.start,
              fov: field.value, remainder });
          }
        }
        emit(Object.freeze({
          ...(modelSourceIds?.length ? {modelSourceIds: Object.freeze(modelSourceIds)} : {}),
          kind: attribute ? 'unsupported-attribute' : alternate ? 'inactive-compatibility-branch' : 'unsupported-element',
          partPath, name: key.qualifiedName, namespaceUri: key.namespaceUri, characterStart: range.start,
          characterEnd: range.end, parent: attribute ? path : parent, position, scope,
          shapeIds: Object.freeze([...ids]), relationshipIds: Object.freeze([...links]),
          ...(creationId ? { drawingCreationId: creationId } : {}), ...binding, ...modelOwner, ...(camera ? { camera } : {}),
          lexical, fingerprint: digest(attribute ? attribute.value ?? '' : serializeOoxmlXml({ kind: 'document', children: [node] })),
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
      if (alternate || !design.has(node) && (unregistered.has(node)
        || unknown(node.name) && node !== editableAdvice && !ownedGuideSettings && !ownedIdentity && !ownedProperty && !ownedHandoutOrder)) preserve();
      if (alternate) continue;
      node.attributes.forEach((attribute, i) => { if (unknown(attribute.name)) preserve(attribute, i); });
      walk(node.children, path, scope, shapes, node, shape);
    }
  }
  walk(document.children, '', scopes, []);
}

export function inactivePptxBranches(inactive: WeakSet<object>) {
  return (branches: { selected: number | 'fallback' | null }, node: import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement) => {
    let choice = 0;
    for (const child of node.children) {
      if (child.kind !== 'element' || child.name.namespaceUri !== ns.markupCompatibility) continue;
      if ((child.name.localName === 'Choice' && branches.selected !== choice++)
        || (child.name.localName === 'Fallback' && branches.selected !== 'fallback')) inactive.add(child);
    }
  };
}

// Look at this text body, including unsaved clones whose IDs have no
// corresponding entry in the original package.
export function hasPptxTextOwners(node: Node): boolean {
  return node.name.localName === 'extLst' || Boolean(unknown(node.name)) || node.name.namespaceUri === ns.markupCompatibility
    || needsPptxAttributeLocations(node)
    || node.children.some(child => child.kind === 'element' && hasPptxTextOwners(child));
}

// Compare native syntax in the editor, without serializing the part. Plain
// text can change beside an extension, but a run split must not clone it.
export function assertPptxTextOwners(before: Node, after: Node, inactive: WeakSet<Node>) {
  function protectedContent(body: Node) {
    const items: unknown[] = [];
    function visit(node: Node, path: string) {
      if (inactive.has(node) || node.name.localName === 'extLst' || unknown(node.name)) {
        items.push([path, node]);
        return;
      }
      for (const attr of node.attributes) if (unknown(attr.name)) items.push([path, attr]);
      const indexes = new Map<string, number>();
      for (const child of node.children) if (child.kind === 'element') {
        const name = child.name.qualifiedName;
        const index = indexes.get(name) ?? 0;
        indexes.set(name, index + 1);
        visit(child, path + '/' + name + '[' + index + ']');
      }
    }
    visit(body, '');
    return items;
  }
  if (!isDeepStrictEqual(protectedContent(before), protectedContent(after)))
    throw new Error('PPTX 编辑会丢失、复制或移动保留扩展或备用分支。');
}
