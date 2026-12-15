// @ts-nocheck
import { isDeepStrictEqual } from 'node:util';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { capturePptxTiming } from '../ast/timingModel.js';
import { optionalAnimationFields } from '../presentation/animationSettings.js';
import { PPTX_EDITABLE_ANIMATIONS } from '../presentation/editorConstants.js';
import { firstChildInNamespace } from '../presentation/editorXmlSupport.js';
import { applyPptxMediaTiming, applyPptxTimingTreeEdit } from './timingTree.js';

const prefix = 'presentation.';
const actionByCommand = Object.freeze({
  [prefix + 'addAnimation']: 'insert',
  [prefix + 'updateAnimation']: 'property',
  [prefix + 'moveAnimation']: 'move',
  [prefix + 'removeAnimation']: 'delete',
});

function timingContext(ast, slide) {
  const profile = ast.source.conformance === 'strict'
    ? { presentationml: OOXML_NAMESPACE.strictPresentationml, drawingml: OOXML_NAMESPACE.strictDrawingml }
    : { presentationml: OOXML_NAMESPACE.presentationml, drawingml: OOXML_NAMESPACE.drawingml };
  const slideName = ooxmlName(slide.timingPrefix ?? 'p', 'sld', profile.presentationml);
  const slideRoot = cloneOoxmlNode(ooxmlElement(slideName, slide.timingAttributes ?? [], slide.timing ? [slide.timing] : []));
  return { inspection: { profile }, slideRoot };
}

function projectTiming(slideRoot, profile, timing) {
  const [projected] = processMarkupCompatibility({ kind: 'document', children: [slideRoot] }, SUPPORTED_PPTX_NAMESPACES).children;
  const effectiveTiming = firstChildInNamespace(projected, 'timing', profile.presentationml);
  return capturePptxTiming(timing, effectiveTiming);
}

export function withPptxMediaTiming(result, slideId, shapeId, previous) {
  const { ast } = result;
  const slides = [...ast.presentation.slides];
  const index = slides.findIndex(item => item.id === slideId);
  const slide = slides[index];
  const context = timingContext(ast, slide);
  const { slideRoot, inspection: { profile } } = context;
  applyPptxMediaTiming(context, findShape(slide.elements, shapeId), previous);
  const timing = firstChildInNamespace(slideRoot, 'timing', profile.presentationml);
  slides[index] = Object.freeze({ ...slide, ...projectTiming(slideRoot, profile, timing), meta: dirtyNodeMeta(slide.meta) });
  const id = `pptx:slide:${slide.id}`;
  const fields = Object.freeze([...new Set([...(ast.dirtyFields[id] ?? []), 'animations'])]);
  return Object.freeze({
    ...result,
    ast: Object.freeze({
      ...ast,
      presentation: Object.freeze({ ...ast.presentation, slides: Object.freeze(slides) }),
      dirtyFields: Object.freeze({ ...ast.dirtyFields, [id]: fields }),
    }),
  });
}

export function editPptxAstAnimation(ast, command) {
  const action = actionByCommand[command.kind];
  if (!action) return undefined;
  const slideIndex = ast.presentation.slides.findIndex(item => item.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const before = slide.animations;
  const beforeIndex = before.findIndex(item => item.id === command.animationId);
  const previous = before[beforeIndex];
  if (action !== 'insert' && !previous) throw new Error(`PPTX animation was not found: ${command.animationId}`);
  if (action === 'move' && command.position === beforeIndex) return noChange(ast);

  const { inspection: { profile }, slideRoot } = timingContext(ast, slide);
  const requireShape = (id, purpose = 'shape') => {
    const found = findShape(slide.elements, id);
    if (!found) throw new Error(`PPTX ${purpose} was not found: ${id}`);
    return found;
  };
  const context = {
    inspection: { profile },
    slideRoot,
    requireShape,
    hasTextShape: id => !!requireShape(id).textBody,
    textOf: id => requireShape(id).text,
    requireMediaBookmark(shapeId, name) {
      const media = requireShape(shapeId);
      if (!['audio', 'video'].includes(media.type)) throw new TypeError('PPTX media playback target is not audio or video');
      if (!media.mediaBookmarks?.some(item => item.name === name)) throw new Error(`PPTX media bookmark was not found: ${name}`);
    },
  };
  applyPptxTimingTreeEdit(context, command, previous);
  const timing = firstChildInNamespace(slideRoot, 'timing', profile.presentationml);
  if (isDeepStrictEqual(slide.timing, timing)) return noChange(ast);
  const updatedTiming = projectTiming(slideRoot, profile, timing);
  const { animations } = updatedTiming;
  const known = new Set(before.map(item => item.id));
  const animation = action === 'insert' ? animations.find(item => !known.has(item.id))
    : animations.find(item => item.id === command.animationId);
  const animationId = animation?.id ?? previous?.id;
  if (!animationId) throw new Error('PPTX timing edit produced no animation identity');
  const afterIndex = animations.findIndex(item => item.id === animationId);
  if ((action === 'delete' && afterIndex >= 0) || (action === 'move' && afterIndex !== command.position)) {
    throw new Error(`PPTX timing edit could not preserve the active time-node structure: ${animationId}`);
  }
  const slideNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:animation:${slide.id}:${animationId}`;
  const structuralChange = changeDetails(action, nodeId, slideNodeId, beforeIndex, afterIndex, previous, animation);
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide, ...updatedTiming,
    meta: dirtyNodeMeta(slide.meta),
  });
  const meta = dirtyNodeMeta(ast.meta);
  const dirtyFields = new Set(ast.dirtyFields[slideNodeId] ?? []);
  dirtyFields.add('animations');
  const changedNodeIds = Object.freeze([slideNodeId, nodeId]);
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta,
      presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      dirtyFields: Object.freeze({ ...ast.dirtyFields, [slideNodeId]: Object.freeze([...dirtyFields]) }),
    }),
    changed: true,
    changedParts: Object.freeze([slide.partPath]),
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze(structuralChange)]),
    inverse: Object.freeze(inverseEdit(command, animationId, previous, beforeIndex)),
  });
}

function findShape(elements, id) {
  for (const element of elements) {
    if (element.id === id) return element;
    const child = findShape(element.children ?? [], id);
    if (child) return child;
  }
}

function changeDetails(action, nodeId, slideNodeId, beforeIndex, afterIndex, before, after) {
  if (action === 'move') return { kind: 'move', nodeId, before: beforeIndex, after: afterIndex };
  if (action === 'property') return { kind: 'property', nodeId, property: 'timing', before, after };
  return { kind: action, nodeId, parentNodeId: slideNodeId + ':animations', position: action === 'insert' ? afterIndex : beforeIndex };
}

function inverseEdit(command, animationId, before, position) {
  const slideId = command.slideId;
  switch (command.kind) {
    case 'presentation.addAnimation':
      return { kind: 'presentation.removeAnimation', slideId, animationId };
    case 'presentation.moveAnimation':
      return { kind: command.kind, slideId, animationId, position };
    case 'presentation.updateAnimation':
      if(command.preset!==undefined||command.presetSubtype!==undefined) {
        return {kind:'pptx.internal.restore',commandKind:command.kind};
      }
      return {
        kind: command.kind, slideId, animationId,
        ...Object.fromEntries(['trigger', 'delayMs', 'durationMs', ...optionalAnimationFields]
          .filter(field => command[field] !== undefined)
          .map(field => [field, before[field] ?? null])),
        ...(command.trigger !== undefined || command.triggerShapeId !== undefined
          ? { trigger: before.trigger, triggerShapeId: before.triggerShapeId ?? null, ...before.mediaBookmarkTrigger } : {}),
      };
    default:
      if (!PPTX_EDITABLE_ANIMATIONS[before.preset] || PPTX_EDITABLE_ANIMATIONS[before.preset].tracks || !before.behaviorTimeNodeId) {
        return { kind: 'pptx.internal.restore', commandKind: command.kind };
      }
      return {
        kind: 'presentation.addAnimation', slideId, animationId, shapeId: before.targetShapeId, preset: before.preset,
        trigger: before.trigger, delayMs: before.delayMs, durationMs: before.durationMs, ...before.mediaBookmarkTrigger,
        ...Object.fromEntries(optionalAnimationFields.filter(field => before[field] !== undefined).map(field => [field, before[field]])),
        ...(['fly-in','crawl-in','fly-out','crawl-out'].includes(before.preset)?{presetSubtype:before.presetSubtype}:{}),
        behaviorTimeNodeId: before.behaviorTimeNodeId, position,
      };
  }
}

function dirtyNodeMeta(meta) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
