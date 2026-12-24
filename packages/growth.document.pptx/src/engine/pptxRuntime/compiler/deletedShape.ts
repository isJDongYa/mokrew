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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxLocalReferenceId } from '../ast/timingReferences.js';
import { matchedAlternative } from '../ast/slideAlternatives.js';
import { relationshipReferences } from '../presentation/editorSlideLifecycle.js';
import { removeUnusedPptxDeletedShapeRelationships } from '../presentation/editorShapesMedia.js';
import { removePptxInkDrawing } from '../presentation/slideInk.js';
import { attribute, elementChildren, findParent, removeNode, requiredShape, pairedModelDrawing, shapeIdentity, slideEditContext } from '../presentation/editorXmlSupport.js';

/** Write a previously planned AST deletion and return its candidate resource relations. */
export function writePptxDeletedShape(entries: Map<string, Uint8Array>, deletion: Pick<Extract<import('../presentationTypes.js').ShapeStructureEdit, {kind:'presentation.deleteShape'}>, 'shapeId' | 'slideId' | 'removedShapeIds' | 'pairedModel' | 'alternate' | 'math' | 'ink'>) {
  const context = slideEditContext(entries, deletion.slideId);
  const target = requiredShape(context.slideRoot, deletion.shapeId);
  const drawing = deletion.pairedModel ? pairedModelDrawing(context.slideRoot, target)?.wrapper
    : deletion.alternate ? previewEnvelope(context.slideRoot,target,deletion.alternate)
    : deletion.math ? mathDrawingEnvelope(context.slideRoot, target) ?? target : target;
  if (!drawing) throw new Error('PPTX object could not be paired with its preview');
  const relationships = deletion.ink ? removePptxInkDrawing(context.slideRoot, target) : relationshipReferences(drawing);
  if (!deletion.ink) {
    const container = findParent(context.slideRoot, drawing);
    if (!container) throw new Error('PPTX shape container disappeared: ' + deletion.shapeId);
    removeNode(container, drawing);
  }

  const removed = new Set(deletion.removedShapeIds.map(pptxLocalReferenceId));
  const detachedEndpoints: OoxmlXmlElement[] = [];
  processMarkupCompatibility({ kind:'document', children:[context.slideRoot] }, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation:true,
    onElement(source, node: OoxmlXmlElement) {
      if (node.name.namespaceUri === context.inspection.profile.drawingml
        && ['stCxn', 'endCxn'].includes(node.name.localName)
        && removed.has(pptxLocalReferenceId(attribute(node, 'id')))) detachedEndpoints.push(source);
    },
  });
  for (const endpoint of detachedEndpoints) {
    const parent = findParent(context.slideRoot, endpoint);
    if (parent) removeNode(parent, endpoint);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return relationships;
}

function previewEnvelope(slideRoot: OoxmlXmlElement,target: OoxmlXmlElement,kind: string) {
  let owner: OoxmlXmlElement | undefined;
  processMarkupCompatibility({kind:'document',children:[slideRoot]},SUPPORTED_PPTX_NAMESPACES,{
    ignorePreservation:true,
    onAlternate(info,wrapper) {
      const match=matchedAlternative(info,wrapper);
      if(match?.picture===target&&match.selected.name.localName===kind)owner=wrapper;
    },
  });
  return owner;
}

function mathDrawingEnvelope(slideRoot: OoxmlXmlElement, shape: OoxmlXmlElement) {
  const mc = OOXML_NAMESPACE.markupCompatibility;
  const choice = findParent(slideRoot, shape);
  if (choice?.name.namespaceUri !== mc || choice.name.localName !== 'Choice') return undefined;
  const container = findParent(slideRoot, choice);
  if (container?.name.namespaceUri !== mc || container.name.localName !== 'AlternateContent') return undefined;
  const branches = elementChildren(container);
  if (!branches.some(branch => branch.name.namespaceUri === mc && branch.name.localName === 'Fallback')) return undefined;
  const id = shapeIdentity(shape);
  // Remove the envelope only when every branch represents this same single drawing.
  return branches.every(branch => {
    const alternatives = elementChildren(branch);
    const candidate = itemAt(alternatives, 0);
    return branch.name.namespaceUri === mc && ['Choice', 'Fallback'].includes(branch.name.localName)
      && alternatives.length === 1 && candidate.name.namespaceUri === shape.name.namespaceUri
      && candidate.name.localName === 'sp' && shapeIdentity(candidate) === id;
  }) ? container : undefined;
}

export function reconcilePptxDeletedShapeResources(entries: Map<string, Uint8Array>, slideId: string, relationships: ReadonlySet<string>) {
  if (!relationships.size) return;
  removeUnusedPptxDeletedShapeRelationships(slideEditContext(entries, slideId), [...relationships]);
}
