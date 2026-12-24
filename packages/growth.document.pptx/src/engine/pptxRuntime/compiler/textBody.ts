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
import type { SlideEditContext } from '../presentation/editorXmlSupport.js';
import type { PresentationSnapshot, PresentationTextLink } from '../presentationTypes.js';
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
export function writePptxTextBody(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, syntax: OoxmlXmlElement, pictures: PresentationSnapshot['textPictureAssets'], mathFallback: OoxmlXmlElement | undefined, links: Readonly<Record<string, PresentationTextLink>> | undefined, wrapMathShape = false, bound?: ReturnType<typeof import('../presentation/editorXmlSupport.js').boundSlideContext>) {
  const context = bound ?? slideEditContext(entries, slideId);
  const shape = requiredShape(context.slideRoot, shapeId);
  const namespace = 'inspection' in context ? context.inspection.profile.presentationml : context.slideRoot.name.namespaceUri;
  let previous = firstOoxmlElement(shape, namespace, 'txBody');
  if (!previous) {
    const sources = new WeakMap<OoxmlXmlElement, OoxmlXmlElement>();
    processMarkupCompatibility(context.slideDocument, SUPPORTED_PPTX_NAMESPACES, {
      onElement(source: OoxmlXmlElement, effective: OoxmlXmlElement) {
        if (source === shape) {
          const body = firstOoxmlElement(effective, namespace, 'txBody');
          if (body) previous = sources.get(body);
        }
        else if (effective.name.namespaceUri === namespace && effective.name.localName === 'txBody') sources.set(effective, source);
      },
    });
  }
  const written = cloneOoxmlNode(syntax);
  const oldRelationships = previous ? referencedPptxRelationshipIds(previous) : new Set<string>();
  if (previous) {
    const parent = findParent(shape, previous);
    if (!parent) throw new Error('Missing PPTX XML parent');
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
  if ('inspection' in context) writeTextRelationships(context, written, oldRelationships, pictures, links);
  else if (oldRelationships.size || referencedPptxRelationshipIds(written).size) throw new Error('Unexpected PPTX text relationship');
}

export function writeTextRelationships(context: SlideEditContext, written: OoxmlXmlElement, oldRelationships: Set<string>, pictures: PresentationSnapshot['textPictureAssets'], links: Readonly<Record<string, PresentationTextLink>> | undefined) {
  const { entries, slide } = context;
  const slideId = slide.id;
  const nextRelationships = referencedPptxRelationshipIds(written);
  const additions: PresentationTextLink[] = [];
  for (const pending of Object.values(links ?? {})) {
    if (!nextRelationships.has(pending.id)) continue;
    // Created slides have no physical part name until structure is emitted.
    let link = pending;
    if (pending.targetSlideId) {
      const page = context.inspection.parts.slides.find(item => item.id === pending.targetSlideId);
      if (!page) throw new Error('PPTX text hyperlink has no live destination: ' + pending.targetSlideId);
      link = { ...pending, target: relativeTarget(slide.partPath, page.partPath), resolvedTarget: page.partPath };
    }
    const previous = slide.relationships.find(rel => rel.id === link.id);
    if (!previous) additions.push(link);
    else if (previous.target !== link.target || previous.targetMode !== link.targetMode || previous.type !== link.type) {
      throw new Error('PPTX text hyperlink conflicts with an existing relationship: ' + link.id);
    }
  }
  const overrides: Record<string, string> = {};
  const type = context.inspection.profile.documentRelationships + '/image';
  for (const [part, asset] of Object.entries(pictures ?? {})) {
    const id = asset.relationshipId;
    if (!asset.slideIds.includes(slideId) || !nextRelationships.has(id)) continue;
    const previous = context.slide.relationships.find((relationship) => relationship.id === id);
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
    if (!previous) additions.push({ id, type, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal' as const });
  }
  if (Object.keys(overrides).length) updateOoxmlContentTypes(entries, { overrides });
  if (additions.length || [...oldRelationships].some(id => !nextRelationships.has(id))) {
    reconcilePptxTextRelationships(context, oldRelationships, additions, ['slide']);
  }
}

function writeMathFallback(slideRoot: OoxmlXmlElement, shape: OoxmlXmlElement, namespace: string, syntax: OoxmlXmlElement) {
  const mc = OOXML_NAMESPACE.markupCompatibility;
  const choice = findParent(slideRoot, shape);
  const alternate = choice?.name.namespaceUri === mc && choice.name.localName === 'Choice' ? findParent(slideRoot, choice) : undefined;
  const fallback = alternate?.name.namespaceUri === mc && alternate.name.localName === 'AlternateContent'
    ? firstOoxmlElement(alternate, mc, 'Fallback') : undefined;
  const fallbackShape = fallback && firstOoxmlElement(fallback, namespace, 'sp');
  const previous = fallbackShape && shapeIdentity(fallbackShape) === shapeIdentity(shape)
    ? firstOoxmlElement(fallbackShape, namespace, 'txBody') : undefined;
  if (!fallbackShape || !previous) throw new Error('PPTX equation compatibility text source is missing');
  fallbackShape.children.splice(fallbackShape.children.indexOf(previous), 1, cloneOoxmlNode(syntax));
}
