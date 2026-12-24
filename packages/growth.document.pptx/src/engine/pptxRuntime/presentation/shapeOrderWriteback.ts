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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { attribute, directShapeIdentity, elementChildren, firstChildInNamespace, root } from './editorXmlSupport.js';
import { relativePptxShapePosition } from './shapeOrder.js';

type Element = {
  kind: 'element';
  name: { localName: string; namespaceUri: string };
  attributes: readonly { name: Element['name']; value: string }[];
  children: Child[];
};
type Child = Element | { kind: string };
type OrderEdit = Readonly<{
  shapeId: string;
  siblingOrder?: readonly string[];
  position?: number;
  relativeToShapeId?: string;
  placement?: string;
}>;
type Bounds = { first: number; last: number; count: number };
const drawingNames = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp', 'contentPart']);

export function writePptxDrawingOrder(sourceRoot: Element, edit: OrderEdit): boolean {
  const originals = new WeakMap<Element, Element>();
  const projection = processMarkupCompatibility({ kind: 'document', children: [sourceRoot as OoxmlXmlNode] }, SUPPORTED_PPTX_NAMESPACES, {
    onElement(source: Element, projected: Element) { originals.set(projected, source); },
  });
  const namespace = sourceRoot.name.namespaceUri;
  const tree = firstChildInNamespace(firstChildInNamespace(root(projection), 'cSld', namespace), 'spTree', namespace);
  if (!tree) throw new Error('PPTX slide shape tree is missing');

  const matching = findSiblingSets(tree, edit.shapeId);
  if (matching.length !== 1) throw new Error(`PPTX shape was not found or duplicated: ${edit.shapeId}`);
  const siblings = itemAt(matching, 0);
  const byId = new Map(siblings.shapes.map(shape => [drawingId(shape), shape]));
  const oldOrder = siblings.shapes.map(drawingId);
  const order = edit.siblingOrder ?? reposition(oldOrder, edit);
  if (order.length !== oldOrder.length || new Set(order).size !== byId.size || byId.size !== oldOrder.length
    || order.some(id => !byId.has(id))) throw new Error('PPTX drawing order does not match the current drawing parent');
  if (order.every((id, index) => id === oldOrder[index])) return false;

  const parent = originals.get(siblings.parent);
  if (!parent) throw new Error('PPTX drawing order has no authored parent');
  const ranks = new Map(order.map((id, index) => {
    const shape = byId.get(id);
    const original = shape && originals.get(shape);
    if (!original) throw new Error('PPTX drawing has no authored source: ' + id);
    return [original, index] as const;
  }));
  permuteDrawingChildren(parent, ranks);
  return true;
}

function findSiblingSets(parent: Element, id: string): { parent: Element; shapes: Element[] }[] {
  const shapes = (elementChildren(parent as OoxmlXmlElement, undefined) as Element[]).filter(shape => drawingNames.has(shape.name.localName));
  const matches = shapes.filter(shape => drawingId(shape) === id).map(() => ({ parent, shapes }));
  for (const shape of shapes) {
    if (shape.name.localName === 'grpSp') matches.push(...findSiblingSets(shape, id));
  }
  return matches;
}

function drawingId(shape: Element): string {
  const id = attribute(directShapeIdentity(shape as OoxmlXmlElement), 'id');
  if (id || shape.name.localName !== 'contentPart') return id ?? '';
  return shape.attributes.find(({ name }) => name.localName === 'id' && (
    name.namespaceUri === OOXML_NAMESPACE.relationshipAttributes || name.namespaceUri === OOXML_NAMESPACE.strictRelationshipAttributes))?.value ?? '';
}

function reposition(before: string[], edit: OrderEdit): string[] {
  const current = before.indexOf(edit.shapeId);
  const position = edit.relativeToShapeId === undefined ? edit.position
    : relativePptxShapePosition(current, before.indexOf(edit.relativeToShapeId), edit.placement);
  if (typeof position !== 'number' || !Number.isSafeInteger(position) || position < 0 || position >= before.length) {
    throw new RangeError(`PPTX shape z-order position must be between 0 and ${before.length - 1}: ${position}`);
  }
  const order = before.slice();
  order.splice(current, 1);
  order.splice(position, 0, edit.shapeId);
  return order;
}

function permuteDrawingChildren(node: Element, ranks: ReadonlyMap<Element, number>): Bounds | undefined {
  const rank = ranks.get(node);
  if (rank !== undefined) return { first: rank, last: rank, count: 1 };
  const slots: { slot: number; child: Element; bounds: Bounds }[] = [];
  for (const [slot, item] of node.children.entries()) {
    if (item.kind !== 'element') continue;
    const child = item as Element;
    const bounds = permuteDrawingChildren(child, ranks);
    if (bounds) slots.push({ slot, child, bounds });
  }
  if (!slots.length) return;
  const ordered = slots.slice().sort((a, b) => a.bounds.first - b.bounds.first);
  const first = itemAt(ordered, 0).bounds.first;
  const last = itemAt(ordered, ordered.length - 1).bounds.last;
  const count = ordered.reduce((total, { bounds }) => total + bounds.count, 0);
  if (last - first + 1 !== count) {
    throw new Error('PPTX drawing order cannot split the objects of an AlternateContent or extension wrapper');
  }
  for (const [index, { slot }] of slots.entries()) node.children[slot] = itemAt(ordered, index).child;
  return { first, last, count };
}
