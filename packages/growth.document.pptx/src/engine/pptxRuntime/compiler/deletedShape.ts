// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxLocalReferenceId } from '../ast/timingReferences.js';
import { relationshipReferences } from '../presentation/editorSlideLifecycle.js';
import { removeUnusedPptxDeletedShapeRelationships } from '../presentation/editorShapesMedia.js';
import { removePptxInkDrawing } from '../presentation/slideInk.js';
import { attribute, findParent, removeNode, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

/** Write a previously planned AST deletion and return its candidate resource relations. */
export function writePptxDeletedShape(entries, deletion) {
  const context = slideEditContext(entries, deletion.slideId);
  const target = requiredShape(context.slideRoot, deletion.shapeId);
  const relationships = deletion.ink ? removePptxInkDrawing(context.slideRoot, target) : relationshipReferences(target);
  if (!deletion.ink) {
    const container = findParent(context.slideRoot, target);
    if (!container) throw new Error('PPTX shape container disappeared: ' + deletion.shapeId);
    removeNode(container, target);
  }

  const removed = new Set(deletion.removedShapeIds.map(pptxLocalReferenceId));
  const detachedEndpoints = [];
  processMarkupCompatibility({ kind:'document', children:[context.slideRoot] }, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation:true,
    onElement(source, node) {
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

export function reconcilePptxDeletedShapeResources(entries, slideId, relationships) {
  if (!relationships.size) return;
  removeUnusedPptxDeletedShapeRelationships(slideEditContext(entries, slideId), [...relationships]);
}
