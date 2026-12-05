// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, firstOoxmlElement, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { reconcilePptxTextRelationships } from '../presentation/editorTextTransition.js';
import {
  findParent, insertBeforeNamedChildren, referencedPptxRelationshipIds, requiredShape, slideEditContext,
} from '../presentation/editorXmlSupport.js';

/** Write the specific authored text subtree and preserve the rest of the source slide. */
export function writePptxTextBody(entries, slideId, shapeId, syntax) {
  const context = slideEditContext(entries, slideId);
  const shape = requiredShape(context.slideRoot, shapeId);
  const namespace = context.inspection.profile.presentationml;
  let previous = firstOoxmlElement(shape, namespace, 'txBody');
  if (!previous) {
    const sources = new WeakMap();
    processMarkupCompatibility(context.slideDocument, SUPPORTED_PPTX_NAMESPACES, {
      onElement(source, effective) {
        if (source === shape) previous = sources.get(firstOoxmlElement(effective, namespace, 'txBody'));
        else if (effective.name.namespaceUri === namespace && effective.name.localName === 'txBody') sources.set(effective, source);
      },
    });
  }
  const written = cloneOoxmlNode(syntax);
  const oldRelationships = previous ? referencedPptxRelationshipIds(previous) : new Set();
  if (previous) {
    const parent = findParent(shape, previous);
    parent.children.splice(parent.children.indexOf(previous), 1, written);
  } else {
    insertBeforeNamedChildren(shape, written, ['extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  const nextRelationships = referencedPptxRelationshipIds(written);
  if ([...oldRelationships].some(id => !nextRelationships.has(id))) {
    reconcilePptxTextRelationships(context, oldRelationships, []);
  }
}
