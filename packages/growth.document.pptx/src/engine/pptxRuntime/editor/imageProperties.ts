// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/imageProperties.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { applyPptxDrawingObject3dEdit } from '../presentation/drawing3d.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { projectPptxPictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import { editPptxPictureEffectMarkup, pptxPictureEffectCommands } from './pictureEffects.js';

export const isPptxPictureResourceEdit = kind => kind === 'presentation.setObject3d';

export function editPptxPictureResource(previous, ast, command) {
  const entries = new Map(previous);
  const shapeId = applyPptxDrawingObject3dEdit(entries, command) ?? command.shapeId;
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
  const property = 'appearance3d';
  return {
    entries, ast: Object.freeze({ ...next, meta, dirtyNodeIds, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({ changed: true, changedNodeIds: dirtyNodeIds, changedParts: Object.freeze(changedParts),
      structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property })]),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}

export function editPptxAstImageProperties(ast, command) {
  const effectEdit = pptxPictureEffectCommands.has(command.kind);
  if (!effectEdit && !['presentation.setImageCrop', 'presentation.setImageFillMode'].includes(command.kind)) return undefined;
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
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

  const property = command.kind === 'presentation.setImageCrop' ? 'crop' : 'fillMode';
  const value = property === 'crop' ? validatedCrop(command.crop) : validatedFillMode(command.fillMode);
  const previous = image[property];
  if (JSON.stringify(previous) === JSON.stringify(value)) return noChange(ast);
  return updateImage(ast, slide, slideIndex, image, property, { [property]: value }, { property, before: previous, after: value }, {
    kind: command.kind, slideId: slide.id, shapeId: image.id, [property]: previous,
  });
}

function updateImage(ast, slide, slideIndex, image, dirtyField, values, change, inverse) {
  const nodeId = `pptx:shape:${slide.id}:${image.id}`;
  const apply = element => Object.freeze({ ...element, ...values, ...(element.meta ? { meta: dirtyNodeMeta(element.meta) } : {}) });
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
      dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, [dirtyField]),
    }),
    changed: true,
    changedParts: Object.freeze([slide.partPath]),
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, ...change })]),
    inverse: Object.freeze(inverse),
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
  const next = elements.map((element) => {
    if (element.id === shapeId) return update(element);
    if (!element.children) return element;
    const children = updateElement(element.children, shapeId, update);
    return children === element.children ? element : Object.freeze({ ...element, children });
  });
  return next.every((element, index) => element === elements[index]) ? elements : Object.freeze(next);
}

function addDirtyFields(current, nodeId, fields) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta) {
  if (meta.dirtyState === 'modified' || meta.dirtyState === 'created') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
