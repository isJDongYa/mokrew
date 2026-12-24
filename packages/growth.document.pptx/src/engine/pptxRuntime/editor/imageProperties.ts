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
import { omitUndefined, isList } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { cropDrawingFrame, localDrawingBounds, validatedDrawingCrop } from './drawingFrame.js';
import { normalizePictureFillPlacement } from '../ast/pictureFills.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { projectPptxPictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import { editPptxPictureEffectMarkup, pptxPictureEffectCommands } from './pictureEffects.js';

export function editPptxAstImageProperties(ast: PresentationSnapshot, command: PresentationEdit) {
  if (!command.kind) return;
  const effectEdit = pptxPictureEffectCommands.has(command.kind);
  if (!effectEdit && !['presentation.setImageCrop', 'presentation.setImageFillMode'].includes(command.kind)) return undefined;
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  const slide = ast.presentation.slides[slideIndex];
  if (!slide) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const image = findElement(slide.elements, command.shapeId);
  if (!image) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (effectEdit) {
    if (image.type !== 'image' || !image.pictureEffectMarkup) {
      throw new TypeError(`PPTX shape is not a still image: ${command.shapeId}`);
    }
    const markup = editPptxPictureEffectMarkup(image.pictureEffectMarkup, command);
    if (markup === image.pictureEffectMarkup) return noChange(ast);
    const projection = projectPptxPictureEffectMarkup(markup.effects.map(({ value }) => value));
    return updateImage(ast, slide, slideIndex, image, 'pictureEffectMarkup', { pictureEffectMarkup: markup, ...projection },
      { property: 'pictureEffects', before: image.pictureEffects, after: projection.pictureEffects },
      { kind: 'pptx.internal.restore', commandKind: command.kind });
  }
  // Media also uses p:pic, but its AST deliberately owns a different command family.
  if (image.type !== 'image') return undefined;
  if (image.locks?.noCrop === true) {
    throw new Error(`PPTX picture editing is locked for shape ${image.id} (noCrop)`);
  }

  if (command.kind === 'presentation.setImageFillMode') {
    if (command.fillMode === 'stretch' && command.tile !== undefined) throw new TypeError('PPTX stretch cannot use tile settings');
    if (command.tile !== undefined && (!command.tile || typeof command.tile!=='object' || isList(command.tile))) {
      throw new TypeError('PPTX tile settings must be an object');
    }
    const before = omitUndefined({ fillMode: image.fillMode, tile: image.tile });
    if (command.fillMode === image.fillMode && command.tile === undefined) return noChange(ast);
    const placement=normalizePictureFillPlacement({mode:command.fillMode,tile:{...image.tile,...command.tile}});
    const after={fillMode:placement.mode,tile:placement.mode === 'tile' ? placement.tile : undefined};
    if (JSON.stringify(before)===JSON.stringify(after)) return noChange(ast);
    return updateImage(ast,slide,slideIndex,image,'fillMode',after,
      {property:'fillMode',before,after:omitUndefined(after)},
      {kind:command.kind,slideId:slide.id,shapeId:image.id,...before});
  }
  const property='crop';
  const value=validatedDrawingCrop(command.crop);
  const previous = image[property];
  const changedValue = JSON.stringify(previous) !== JSON.stringify(value);
  const unlockedFrame = !image.locks?.noMove && !image.locks?.noResize;
  let frame: PresentationDrawing['bounds'] | undefined;
  if (property === 'crop' && command.frame !== undefined) {
    if (!unlockedFrame) throw new Error(`PPTX crop frame is locked for shape ${image.id}`);
    frame = localDrawingBounds(image, command.frame);
  } else if (property === 'crop' && changedValue && command.resizeFrame === true && unlockedFrame) {
    frame = cropDrawingFrame(image, previous ?? { left: 0, right: 0, top: 0, bottom: 0 }, value);
  }
  const proposed = frame;
  if (proposed && (['x','y','width','height'] as const).every(key => image.bounds[key] === proposed[key])) frame = undefined;
  if (!changedValue && !frame) return noChange(ast);
  return updateImage(ast, slide, slideIndex, image, changedValue ? property : 'transform',
    { ...(changedValue ? { [property]: value } : {}), ...(frame ? { bounds: frame, transformExplicit: true } : {}) },
    changedValue ? { property, before: previous, after: value } : undefined, frame
      ? { kind: 'pptx.internal.restore', commandKind: command.kind }
      : { kind: command.kind, slideId: slide.id, shapeId: image.id, [property]: previous }, frame);
}

type PictureValue = PresentationDrawing['pictureEffects' | 'crop'] |
  Pick<PresentationDrawing, 'fillMode'|'tile'>;

function updateImage(ast: PresentationSnapshot, slide: PresentationSlide, slideIndex: number, image: PresentationDrawing, dirtyField: string,
  values: Partial<Pick<PresentationDrawing, 'crop' | 'bounds' | 'transformExplicit'>> | { fillMode: string; tile: PresentationDrawing['tile'] } |
    (ReturnType<typeof projectPptxPictureEffectMarkup> & Pick<PresentationDrawing, 'pictureEffectMarkup'>), change: {property:string; before:PictureValue; after:PictureValue} | undefined,
  inverse: PresentationEdit, frame?: PresentationDrawing['bounds']) {
  const nodeId = `pptx:shape:${slide.id}:${image.id}`;
  const apply = (element: PresentationDrawing) => Object.freeze(omitUndefined({ ...element, ...values, ...(element.meta ? { meta: dirtyNodeMeta(element.meta) } : {}) }));
  const elements = updateElement(slide.elements, image.id, apply);
  const directElements = slide.directElements && updateElement(slide.directElements, image.id, apply);
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({ ...slide, elements, directElements });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, frame ? [dirtyField, 'transform'] : [dirtyField]),
    }),
    changed: true,
    changedParts: Object.freeze([slide.partPath]),
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([
      ...(change ? [Object.freeze({ kind: 'property', nodeId, ...change })] : []),
      ...(frame ? [Object.freeze({ kind: 'property', nodeId, property: 'bounds', before: image.bounds, after: frame })] : [])]),
    inverse: Object.freeze(inverse),
  });
}

function findElement(elements: readonly PresentationDrawing[], shapeId: string | undefined): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
}

function updateElement(elements: readonly PresentationDrawing[], shapeId: string, update: (element: PresentationDrawing) => PresentationDrawing): readonly PresentationDrawing[] {
  const next = elements.map((element) => {
    if (element.id === shapeId) return update(element);
    if (!element.children) return element;
    const children = updateElement(element.children, shapeId, update);
    return children === element.children ? element : Object.freeze({ ...element, children });
  });
  return next.every((element, index) => element === elements[index]) ? elements : Object.freeze(next);
}

function addDirtyFields(current: PresentationSnapshot['dirtyFields'], nodeId: string, fields: readonly string[]) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta>) {
  if (meta.dirtyState === 'modified' || meta.dirtyState === 'created') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
