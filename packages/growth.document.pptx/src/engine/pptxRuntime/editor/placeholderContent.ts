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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { pptxPlaceholderContent } from '@mokrew/pptx-shared/pptx-placeholders';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import { validateBounds } from '../presentation/editorXmlSupport.js';

export function pptxContentPlacement(ast: PresentationSnapshot, slide: PresentationSlide, command: PresentationEdit, kind: string) {
  if (command.placeholderId === undefined) {
    return { id: allocatePptxSlideShapeId(ast, slide, command.shapeId), bounds: validateBounds(command.bounds) };
  }
  const source = slide.elements.find((shape: PresentationDrawing) => shape.id === command.placeholderId);
  if (!source || !pptxPlaceholderContent(source).some(name => name === kind)
      || !(slide.directElements ?? slide.elements).some(shape => shape.id === source.id)) {
    throw new Error('The target is no longer an empty PPTX content placeholder');
  }
  if (command.shapeId !== undefined && command.shapeId !== source.id) {
    throw new Error('PPTX content insertion must keep the placeholder identity');
  }
  return { id: source.id, bounds: validateBounds(source.bounds), source,
    placeholder: Object.freeze(omitUndefined({ id: source.id, rotation: source.rotation,
      flipHorizontal: source.flipHorizontal, flipVertical: source.flipVertical })) };
}

export function withPptxContentPlaceholder<T extends PresentationDrawing>(drawing: T, placement: {source?: PresentationDrawing}) {
  const source = placement.source;
  if (!source) return drawing;
  return Object.freeze(omitUndefined({
    description: source.description, decorative: source.decorative, clickAction: source.clickAction, hoverAction: source.hoverAction,
    ...(drawing.type !== 'chart' ? { ...optionalField('title', source.title) } : {}),
    ...drawing,
    placeholder: source.placeholder, placeholderSources: source.placeholderSources,
    rotation: source.rotation, flipHorizontal: source.flipHorizontal, flipVertical: source.flipVertical,
  }));
}

export function putPptxContentDrawing(elements: readonly PresentationDrawing[], drawing: PresentationDrawing, placement: ReturnType<typeof pptxContentPlacement>) {
  return Object.freeze(placement?.placeholder
    ? elements.map(element => element.id === drawing.id ? drawing : element)
    : [...elements, drawing]);
}

export function withoutPptxPlaceholderShapeEdits(ast: PresentationSnapshot, slideId: string, placement?: {id?: string; placeholder?: import('../ast/chartInsertion.js').PptxChartInsertion['placeholder']}) {
  if (!placement?.placeholder || !placement.id) return {};
  const id = placement.id;
  const nodeId = `pptx:shape:${slideId}:${id}`;
  const { [nodeId]: fields, ...remaining } = ast.dirtyFields ?? {};
  const compatible = (fields ?? []).filter((field) => ['hidden', 'title', 'description', 'decorative', 'clickAction', 'hoverAction'].includes(field));
  const dirtyFields = Object.freeze(compatible.length ? { ...remaining, [nodeId]: Object.freeze(compatible) } : remaining);
  const source = ast.textBodiesBySlide?.[slideId];
  if (!source || !Object.hasOwn(source.boxes, id)) return { dirtyFields };
  const { [id]: _removed, ...boxes } = source.boxes;
  return { dirtyFields, textBodiesBySlide: Object.freeze({
    ...ast.textBodiesBySlide, [slideId]: Object.freeze({ ...source, boxes: Object.freeze(boxes) }),
  }) };
}
