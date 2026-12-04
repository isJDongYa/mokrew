// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/animations.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { optionalAnimationFields, validatePptxAnimationSettings } from '../presentation/animationSettings.js';
import { PPTX_EDITABLE_ANIMATIONS } from '../presentation/editorConstants.js';

const BASIC_TRIGGERS = new Set(['onClick', 'withPrevious', 'afterPrevious', 'shapeClick']);

export function editPptxAstAnimation(ast, command) {
  if (command.kind === 'presentation.addAnimation') return addAnimation(ast, command);
  if (command.kind === 'presentation.updateAnimation') return updateAnimation(ast, command);
  if (command.kind === 'presentation.moveAnimation') return moveAnimation(ast, command);
  if (command.kind === 'presentation.removeAnimation') return removeAnimation(ast, command);
  return undefined;
}

function addAnimation(ast, command) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  if (!findElement(slide.elements, command.shapeId)) {
    throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  }
  const preset = PPTX_EDITABLE_ANIMATIONS[command.preset];
  if (!preset) throw new TypeError(`PPTX animation preset is unsupported: ${command.preset}`);
  const trigger = command.trigger ?? 'onClick';
  if (!BASIC_TRIGGERS.has(trigger) || command.mediaShapeId !== undefined || command.bookmarkName !== undefined) {
    return undefined;
  }
  const settings = validatePptxAnimationSettings({
    ...(preset.effect === 'color' ? { color: '#D97634' } : {}),
    ...(preset.effect === 'path' ? { motionPath: 'M 0 0 L 0.25 0 E' } : {}),
    ...command,
  }, command.preset);
  validateParagraphBuild(slide, command.shapeId, settings.paragraphBuild);
  const triggerShapeId = validatedShapeTrigger(slide, trigger, command.triggerShapeId);
  const delayMs = nonnegativeInteger(command.delayMs ?? 0, 'delayMs');
  const durationMs = nonnegativeInteger(command.durationMs ?? 500, 'durationMs');
  const position = command.position ?? slide.animations.length;
  if (!Number.isSafeInteger(position) || position < 0 || position > slide.animations.length) {
    throw new RangeError(`PPTX animation position is out of range: ${position}`);
  }
  const identities = command.animationId && command.behaviorTimeNodeId
    ? [command.animationId, command.behaviorTimeNodeId]
    : allocateTimingNodeIds(slide.timingNodeIds);
  const [animationId, behaviorTimeNodeId] = identities;
  const usedIds = new Set(slide.timingNodeIds ?? []);
  if (animationId === behaviorTimeNodeId || identities.some((id) => usedIds.has(id))) {
    throw new Error(`PPTX animation timing node identity already exists: ${animationId}/${behaviorTimeNodeId}`);
  }
  const animation = Object.freeze({
    id: animationId,
    behaviorTimeNodeId,
    presetId: preset.presetId,
    presetClass: preset.presetClass,
    presetSubtype: 0,
    preset: command.preset,
    trigger,
    ...(triggerShapeId ? { triggerShapeId } : {}),
    ...withoutDefaults(settings),
    targetShapeId: command.shapeId,
    delayMs,
    durationMs,
    fill: 'hold',
  });
  const animations = [...slide.animations];
  animations.splice(position, 0, animation);
  const edit = Object.freeze({
    kind: command.kind,
    slideId: slide.id,
    shapeId: command.shapeId,
    preset: command.preset,
    trigger,
    ...(triggerShapeId ? { triggerShapeId } : {}),
    ...withoutDefaults(settings),
    delayMs,
    durationMs,
    animationId,
    behaviorTimeNodeId,
    position,
  });
  return animationCollectionChange(ast, { slideIndex, slide }, {
    animations: Object.freeze(animations),
    timingNodeIds: Object.freeze([...(slide.timingNodeIds ?? []), animationId, behaviorTimeNodeId]),
    edit,
    changedNodeId: `pptx:animation:${slide.id}:${animationId}`,
    structuralChange: Object.freeze({
      kind: 'insert', nodeId: `pptx:animation:${slide.id}:${animationId}`,
      parentNodeId: `pptx:slide:${slide.id}:animations`, position,
    }),
    inverse: Object.freeze({ kind: 'presentation.removeAnimation', slideId: slide.id, animationId }),
  });
}

function updateAnimation(ast, command) {
  const target = animationContext(ast, command.slideId, command.animationId);
  if (command.mediaShapeId !== undefined || command.bookmarkName !== undefined
    || command.trigger === 'mediaBookmark' || target.animation.trigger === 'mediaBookmark') return undefined;
  const touched = ['trigger', 'delayMs', 'durationMs', ...optionalAnimationFields].filter((field) => command[field] !== undefined);
  if (touched.length === 0) throw new TypeError('PPTX animation update requires timing, trigger, or effect fields');
  if (command.trigger !== undefined && !BASIC_TRIGGERS.has(command.trigger)) {
    throw new TypeError(`PPTX animation trigger is unsupported: ${command.trigger}`);
  }
  for (const field of ['delayMs', 'durationMs']) {
    if (command[field] !== undefined
      && (!Number.isSafeInteger(command[field]) || command[field] < 0)) {
      throw new TypeError(`PPTX ${field} must be a nonnegative integer`);
    }
    if (command[field] !== undefined && target.animation[field] === undefined) return undefined;
  }
  const trigger = command.trigger ?? target.animation.trigger;
  const triggerShapeId = validatedShapeTrigger(target.slide, trigger, command.triggerShapeId
    ?? (trigger === 'shapeClick' ? target.animation.triggerShapeId : undefined));
  if (command.trigger !== undefined && !touched.includes('triggerShapeId') && triggerShapeId !== target.animation.triggerShapeId) {
    touched.push('triggerShapeId');
  }
  const changes = { ...Object.fromEntries(touched.map((field) => [field, command[field]])),
    ...validatePptxAnimationSettings(command, target.animation.preset) };
  if (touched.includes('triggerShapeId')) changes.triggerShapeId = triggerShapeId ?? null;
  validateParagraphBuild(target.slide, target.animation.targetShapeId, changes.paragraphBuild);
  const value = Object.freeze(withoutDefaults({ ...target.animation, ...changes }));
  validatePptxAnimationSettings(value, target.animation.preset);
  if (JSON.stringify(value) === JSON.stringify(target.animation)) return noChange(ast);
  const inverse = Object.freeze({
    kind: command.kind,
    slideId: target.slide.id,
    animationId: target.animation.id,
    ...Object.fromEntries(touched.map((field) => [field, target.animation[field] ?? null])),
  });
  return animationChange(ast, target, {
    animations: replaceAt(target.slide.animations, target.animationIndex, value),
    edit: Object.freeze({ ...command, ...changes }),
    structuralChange: Object.freeze({
      kind: 'property', nodeId: target.nodeId, property: 'timing',
      before: target.animation, after: value,
    }),
    inverse,
  });
}

function moveAnimation(ast, command) {
  const target = animationContext(ast, command.slideId, command.animationId);
  if (!Number.isSafeInteger(command.position) || command.position < 0
    || command.position >= target.slide.animations.length) {
    throw new RangeError(`PPTX animation position is out of range: ${command.position}`);
  }
  if (command.position === target.animationIndex) return noChange(ast);
  const animations = [...target.slide.animations];
  animations.splice(target.animationIndex, 1);
  animations.splice(command.position, 0, target.animation);
  return animationChange(ast, target, {
    animations: Object.freeze(animations),
    edit: Object.freeze({ ...command }),
    structuralChange: Object.freeze({
      kind: 'move', nodeId: target.nodeId, before: target.animationIndex, after: command.position,
    }),
    inverse: Object.freeze({
      kind: command.kind, slideId: target.slide.id,
      animationId: target.animation.id, position: target.animationIndex,
    }),
  });
}

function removeAnimation(ast, command) {
  const target = animationContext(ast, command.slideId, command.animationId);
  if (!PPTX_EDITABLE_ANIMATIONS[target.animation.preset]
    || !BASIC_TRIGGERS.has(target.animation.trigger)
    || !target.animation.behaviorTimeNodeId
    || target.animation.delayMs === undefined
    || target.animation.durationMs === undefined) return undefined;
  const animations = target.slide.animations.filter(({ id }) => id !== target.animation.id);
  const removedIds = new Set([target.animation.id, target.animation.behaviorTimeNodeId]);
  const inverse = Object.freeze({
    kind: 'presentation.addAnimation',
    slideId: target.slide.id,
    shapeId: target.animation.targetShapeId,
    preset: target.animation.preset,
    trigger: target.animation.trigger,
    ...Object.fromEntries(optionalAnimationFields.flatMap(field => target.animation[field] === undefined ? [] : [[field, target.animation[field]]])),
    delayMs: target.animation.delayMs,
    durationMs: target.animation.durationMs,
    animationId: target.animation.id,
    behaviorTimeNodeId: target.animation.behaviorTimeNodeId,
    position: target.animationIndex,
  });
  return animationCollectionChange(ast, target, {
    animations: Object.freeze(animations),
    timingNodeIds: Object.freeze((target.slide.timingNodeIds ?? []).filter((id) => !removedIds.has(id))),
    edit: Object.freeze({ ...command }),
    changedNodeId: target.nodeId,
    structuralChange: Object.freeze({
      kind: 'delete', nodeId: target.nodeId,
      parentNodeId: `pptx:slide:${target.slide.id}:animations`, position: target.animationIndex,
    }),
    inverse,
  });
}

function validatedShapeTrigger(slide, trigger, shapeId) {
  if (trigger === 'shapeClick') {
    if (typeof shapeId !== 'string' || !findElement(slide.elements, shapeId)) throw new Error(`PPTX trigger shape was not found: ${shapeId}`);
    return shapeId;
  }
  if (shapeId != null) throw new TypeError('PPTX shape trigger requires the shapeClick start');
  return undefined;
}

function withoutDefaults(fields) {
  return Object.fromEntries(Object.entries(fields).filter(([, value]) => value !== null && value !== undefined));
}

function validateParagraphBuild(slide, id, build) {
  if (build != null && !findElement(slide.elements, id)?.textBody?.paragraphs?.length) {
    throw new TypeError('PPTX paragraph build requires an animated text shape');
  }
}

function animationContext(ast, slideId, animationId) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const animationIndex = slide.animations.findIndex(({ id }) => id === animationId);
  if (animationIndex < 0) throw new Error(`PPTX animation was not found: ${animationId}`);
  const animation = slide.animations[animationIndex];
  return { slideIndex, slide, animationIndex, animation, nodeId: `pptx:animation:${slide.id}:${animation.id}` };
}

function animationChange(ast, target, options) {
  const slideNodeId = `pptx:slide:${target.slide.id}`;
  const slides = [...ast.presentation.slides];
  slides[target.slideIndex] = Object.freeze({
    ...target.slide,
    animations: options.animations,
    meta: dirtyNodeMeta(target.slide.meta),
  });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, slideNodeId, target.nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, slideNodeId, ['animations']),
      animationEdits: Object.freeze([...ast.animationEdits, options.edit]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([slideNodeId, target.nodeId]),
    structuralChanges: Object.freeze([options.structuralChange]),
    inverse: options.inverse,
  });
}

function animationCollectionChange(ast, target, options) {
  const slideNodeId = `pptx:slide:${target.slide.id}`;
  const slides = [...ast.presentation.slides];
  slides[target.slideIndex] = Object.freeze({
    ...target.slide,
    animations: options.animations,
    timingNodeIds: options.timingNodeIds,
    meta: dirtyNodeMeta(target.slide.meta),
  });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, slideNodeId, options.changedNodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, slideNodeId, ['animations']),
      animationEdits: Object.freeze([...ast.animationEdits, options.edit]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([slideNodeId, options.changedNodeId]),
    structuralChanges: Object.freeze([options.structuralChange]),
    inverse: options.inverse,
  });
}

function allocateTimingNodeIds(values = []) {
  const maximum = values.reduce((current, value) => {
    const parsed = Number(value);
    return Number.isSafeInteger(parsed) && parsed >= 0 ? Math.max(current, parsed) : current;
  }, 1);
  if (maximum > Number.MAX_SAFE_INTEGER - 2) throw new RangeError('PPTX timing node id space is exhausted');
  return [String(maximum + 1), String(maximum + 2)];
}

function nonnegativeInteger(value, label) {
  if (!Number.isSafeInteger(value) || value < 0) throw new TypeError(`PPTX ${label} must be a nonnegative integer`);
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

function replaceAt(values, index, value) {
  const output = [...values];
  output[index] = value;
  return Object.freeze(output);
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
