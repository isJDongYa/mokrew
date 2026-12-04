// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/imageProperties.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  applyPptxAddImageEdit, applyPptxAddMediaCaptionEdit, applyPptxImageAppearanceEdit, applyPptxImageTransparencyEdit,
  applyPptxMediaPosterEdit, applyPptxReplaceAudioEdit, applyPptxReplaceImageEdit,
  applyPptxReplaceVideoEdit, applyPptxSvgPaintEdit,
} from '../presentation/editorShapesMedia.js';
import { applyPptxDrawingObjectEffectEdit } from '../presentation/pictureShapeEffects.js';
import { applyPptxShapePictureFillEdit } from '../presentation/editorTextTransition.js';
import { applyPptxDrawingObject3dEdit } from '../presentation/drawing3d.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { importPptxPictureSlides } from './pictureSlideImport.js';
import { parsePptxPresentationAst } from './presentationAst.js';

const nativePictureEdits = new Map([
  ['presentation.addImage', applyPptxAddImageEdit],
  ['presentation.replaceImage', applyPptxReplaceImageEdit],
  ['presentation.setPictureEffect', applyPptxDrawingObjectEffectEdit],
  ['presentation.setShapeEffect', applyPptxDrawingObjectEffectEdit],
  ['presentation.setObject3d', applyPptxDrawingObject3dEdit],
  ['presentation.setShapePictureFill', applyPptxShapePictureFillEdit],
  ['presentation.setSvgPaint', applyPptxSvgPaintEdit],
  ['presentation.setImageTransparency', applyPptxImageTransparencyEdit],
  ['presentation.setImageLuminance', applyPptxImageAppearanceEdit],
  ['presentation.setImageTransparentColor', applyPptxImageAppearanceEdit],
  ['presentation.replaceAudio', applyPptxReplaceAudioEdit],
  ['presentation.replaceVideo', applyPptxReplaceVideoEdit],
  ['presentation.setMediaPoster', applyPptxMediaPosterEdit],
  ['presentation.addMediaCaption', applyPptxAddMediaCaptionEdit],
]);
export const isPptxPictureResourceEdit = kind => kind === 'presentation.importPictureSlides' || nativePictureEdits.has(kind);

export function editPptxPictureResource(previous, ast, command) {
  if (command.kind === 'presentation.importPictureSlides') return importPptxPictureSlides(previous, ast, command);
  const entries = new Map(previous);
  const shapeId = nativePictureEdits.get(command.kind)(entries, command) ?? command.shapeId;
  const changedParts = [...new Set([...previous.keys(), ...entries.keys()])].filter(path => {
    const before = previous.get(path), after = entries.get(path);
    return before !== after && (!before || !after || !Buffer.from(before).equals(Buffer.from(after)));
  }).sort();
  if (!changedParts.length) return { entries: previous, ast, result: Object.freeze({ changed: false, changedNodeIds: [] }) };
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = dirtyNodeMeta(next.meta);
  const nodeId = `pptx:shape:${command.slideId}:${shapeId}`;
  const dirtyNodeIds = Object.freeze([nodeId]);
  const insertion = command.kind === 'presentation.addImage';
  const property = command.kind === 'presentation.setImageTransparency' ? 'transparency'
    : ['presentation.replaceImage', 'presentation.replaceAudio', 'presentation.replaceVideo'].includes(command.kind) ? 'resourceId'
      : command.kind === 'presentation.setMediaPoster' ? 'posterResourceId'
        : command.kind === 'presentation.addMediaCaption' ? 'mediaCaptions'
      : command.kind === 'presentation.setSvgPaint' ? command.paint.channel
        : ['presentation.setPictureEffect', 'presentation.setShapeEffect'].includes(command.kind) ? 'effects'
          : command.kind === 'presentation.setShapePictureFill' ? 'fill'
            : command.kind === 'presentation.setObject3d' ? 'appearance3d' : 'pictureEffects';
  return {
    entries, ast: Object.freeze({ ...next, meta, dirtyNodeIds, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({ changed: true, changedNodeIds: dirtyNodeIds, changedParts: Object.freeze(changedParts),
      structuralChanges: Object.freeze([Object.freeze(insertion ? { kind: 'insert', nodeId } : { kind: 'property', nodeId, property })]),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}

export function editPptxAstImageProperties(ast, command) {
  if (!['presentation.setImageCrop', 'presentation.setImageFillMode'].includes(command.kind)) return undefined;
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const image = findElement(slide.elements, command.shapeId);
  if (!image) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  // Media also uses p:pic, but its AST deliberately owns a different command family.
  if (image.type !== 'image') return undefined;
  if (image.locks?.noCrop === true) {
    throw new Error(`PPTX picture editing is locked for shape ${image.id} (noCrop)`);
  }

  const property = command.kind === 'presentation.setImageCrop' ? 'crop' : 'fillMode';
  const value = property === 'crop' ? validatedCrop(command.crop) : validatedFillMode(command.fillMode);
  const previous = image[property];
  if (JSON.stringify(previous) === JSON.stringify(value)) return noChange(ast);
  const nodeId = `pptx:shape:${slide.id}:${image.id}`;
  const elements = updateElement(slide.elements, image.id, (element) => Object.freeze({
    ...element,
    [property]: value,
    meta: dirtyNodeMeta(element.meta),
  }));
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({ ...slide, elements });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, [property]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId, property, before: previous, after: value,
    })]),
    inverse: Object.freeze({
      kind: command.kind,
      slideId: slide.id,
      shapeId: image.id,
      [property]: previous,
    }),
  });
}

function validatedCrop(value) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new TypeError('PPTX image crop must be an object');
  }
  const crop = {};
  for (const field of ['left', 'top', 'right', 'bottom']) {
    const candidate = value[field];
    if (!Number.isFinite(candidate) || candidate < 0 || candidate > 100) {
      throw new TypeError(`PPTX crop.${field} must be between 0 and 100`);
    }
    crop[field] = candidate;
  }
  const remaining = (a, b) => 100_000 - Math.round(crop[a] * 1000) - Math.round(crop[b] * 1000);
  if (remaining('left', 'right') <= 0) throw new RangeError('PPTX horizontal image crop must leave visible content');
  if (remaining('top', 'bottom') <= 0) throw new RangeError('PPTX vertical image crop must leave visible content');
  return Object.freeze(crop);
}

function validatedFillMode(value) {
  if (!['tile', 'stretch'].includes(value)) {
    throw new TypeError('PPTX image fill mode must be tile or stretch');
  }
  return value;
}

function findElement(elements, shapeId) {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
}

function updateElement(elements, shapeId, update) {
  return Object.freeze(elements.map((element) => {
    if (element.id === shapeId) return update(element);
    if (!element.children) return element;
    const children = updateElement(element.children, shapeId, update);
    return children === element.children ? element : Object.freeze({ ...element, children });
  }));
}

function addDirtyFields(current, nodeId, fields) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
