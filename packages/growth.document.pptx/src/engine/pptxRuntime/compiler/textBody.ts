import type { PresentationSlide } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { wrapPptxMathShape } from '../ast/mathDrawing.js';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, firstOoxmlElement, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { reconcilePptxTextRelationships } from '../presentation/editorTextTransition.js';
import {
  findParent, insertBeforeNamedChildren, referencedPptxRelationshipIds, relativeTarget, requiredShape, shapeIdentity, slideEditContext,
} from '../presentation/editorXmlSupport.js';

/** Write the specific authored text subtree and preserve the rest of the source slide. */
export function writePptxTextBody(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, syntax: any, pictures: any[], mathFallback: any, links: any[], wrapMathShape = false, bound: {entries: ReadonlyMap<string, Uint8Array>; [key: string]: any} | undefined = undefined) {
  const context = bound ?? slideEditContext(entries, slideId);
  const shape = requiredShape(context.slideRoot, shapeId);
  const namespace = bound ? bound.slideRoot.name.namespaceUri : context.inspection.profile.presentationml;
  let previous = firstOoxmlElement(shape, namespace, 'txBody');
  if (!previous) {
    const sources = new WeakMap();
    processMarkupCompatibility(context.slideDocument, SUPPORTED_PPTX_NAMESPACES, {
      onElement(source: OoxmlXmlElement, effective: OoxmlXmlElement) {
        if (source === shape) previous = sources.get(firstOoxmlElement(effective, namespace, 'txBody')!);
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
  if (wrapMathShape) {
    const parent = findParent(context.slideRoot,shape);
    if (!parent || shape.name.localName !== 'sp' || !mathFallback)
      throw new Error('Inline equation requires a native text shape with a fallback');
    const copy = cloneOoxmlNode(shape);
    const oldBody = firstOoxmlElement(copy,namespace,'txBody');
    if (!oldBody) throw new Error('Inline equation drawing has no direct text body');
    copy.children.splice(copy.children.indexOf(oldBody),1,cloneOoxmlNode(mathFallback));
    parent.children.splice(parent.children.indexOf(shape),1,wrapPptxMathShape(shape,copy));
  } else if (mathFallback) writeMathFallback(context.slideRoot, shape, namespace, mathFallback);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (!bound) writeTextRelationships(context, written, oldRelationships, pictures, links);
  else if (oldRelationships.size || referencedPptxRelationshipIds(written).size) throw new Error('Unexpected PPTX text relationship');
}

export function writeTextRelationships(context: Record<string, any>, written: OoxmlXmlElement, oldRelationships: Set<unknown>, pictures: any[], links: any[]) {
  const { entries, slide } = context;
  const slideId = slide.id;
  const nextRelationships = referencedPptxRelationshipIds(written);
  const additions = [];
  for (const pending of Object.values(links ?? {})) {
    if (!nextRelationships.has(pending.id)) continue;
    // Created slides have no physical part name until structure is emitted.
    let link = pending;
    if (pending.targetSlideId) {
      const page = context.inspection.parts.slides.find((item: PresentationSlide) => item.id === pending.targetSlideId);
      if (!page) throw new Error('PPTX text hyperlink has no live destination: ' + pending.targetSlideId);
      link = { ...pending, target: relativeTarget(slide.partPath, page.partPath), resolvedTarget: page.partPath };
    }
    const previous = slide.relationships.find((rel: Record<string, any>) => rel.id === link.id);
    if (!previous) additions.push(link);
    else if (previous.target !== link.target || previous.targetMode !== link.targetMode || previous.type !== link.type) {
      throw new Error('PPTX text hyperlink conflicts with an existing relationship: ' + link.id);
    }
  }
  const overrides: Record<string, any> = {};
  const type = context.inspection.profile.documentRelationships + '/image';
  for (const [part, asset] of Object.entries(pictures ?? {})) {
    const id = asset.relationshipId;
    if (!asset.slideIds.includes(slideId) || !nextRelationships.has(id)) continue;
    const previous = context.slide.relationships.find((relationship: Record<string, any>) => relationship.id === id);
    if (previous && (previous.type !== type || previous.targetMode !== 'Internal' || previous.resolvedTarget !== part)) {
      throw new Error('PPTX text image relationship conflicts with an existing relationship: ' + id);
    }
    const bytes = Buffer.from(asset.dataBase64, 'base64');
    const current = entries.get(part);
    if (current && !bytes.equals(current)) throw new Error('PPTX text image conflicts with an existing part: ' + part);
    if (!current) entries.set(part, bytes);
    if (ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, part) !== asset.mimeType) {
      overrides[part] = asset.mimeType;
    }
    if (!previous) additions.push({ id, type, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal' });
  }
  if (Object.keys(overrides).length) updateOoxmlContentTypes(entries, { overrides });
  if (additions.length || [...oldRelationships].some(id => !nextRelationships.has(id))) {
    reconcilePptxTextRelationships(context, oldRelationships as Set<string>, additions, ['slide']);
  }
}

function writeMathFallback(slideRoot: OoxmlXmlElement, shape: OoxmlXmlElement, namespace: string, syntax: any) {
  const mc = OOXML_NAMESPACE.markupCompatibility;
  const choice = findParent(slideRoot, shape);
  const alternate = choice?.name.namespaceUri === mc && choice.name.localName === 'Choice' ? findParent(slideRoot, choice) : undefined;
  const fallback = alternate?.name.namespaceUri === mc && alternate.name.localName === 'AlternateContent'
    ? firstOoxmlElement(alternate, mc, 'Fallback') : undefined;
  const fallbackShape = fallback && firstOoxmlElement(fallback, namespace, 'sp');
  const previous = fallbackShape && shapeIdentity(fallbackShape) === shapeIdentity(shape)
    ? firstOoxmlElement(fallbackShape, namespace, 'txBody') : undefined;
  if (!previous) throw new Error('PPTX equation compatibility text source is missing');
  fallbackShape!.children.splice(fallbackShape!.children.indexOf(previous), 1, cloneOoxmlNode(syntax));
}
