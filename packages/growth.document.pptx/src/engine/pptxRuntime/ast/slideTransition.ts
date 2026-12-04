// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/slideTransition.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';

export function applyPptxAstSlideTransition(ast, command) {
  const sourceSlideId = requiredId(command.sourceSlideId, 'sourceSlideId');
  const sourceSlide = ast.presentation.slides.find(({ id }) => id === sourceSlideId);
  if (!sourceSlide) throw new Error(`PPTX slide was not found: ${sourceSlideId}`);
  const targetSlideIds = targetIds(command.targetSlideIds, sourceSlideId);
  const slidesById = new Map(ast.presentation.slides.map((slide) => [slide.id, slide]));
  for (const slideId of targetSlideIds) {
    if (!slidesById.has(slideId)) throw new Error(`PPTX slide was not found: ${slideId}`);
  }

  // Sound copying owns relationship allocation and orphan cleanup, so it remains
  // on the resource-aware package path until relationships are first-class AST nodes.
  if (sourceSlide.transition?.sound
    || targetSlideIds.some((slideId) => slidesById.get(slideId).transition?.sound)) return undefined;

  const sourceTransition = sourceSlide.transition
    ? Object.freeze(structuredClone(sourceSlide.transition))
    : undefined;
  const targetSet = new Set(targetSlideIds);
  const changes = [];
  const inverseCommands = [];
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  let dirtyFields = ast.dirtyFields;
  const slides = ast.presentation.slides.map((slide) => {
    if (!targetSet.has(slide.id)
      || JSON.stringify(slide.transition) === JSON.stringify(sourceTransition)) return slide;
    const nodeId = `pptx:slide:${slide.id}`;
    const previous = slide.transition;
    dirtyNodeIds.add(nodeId);
    dirtyFields = addDirtyFields(dirtyFields, nodeId, ['transition']);
    changes.push(Object.freeze({
      kind: 'property', nodeId, property: 'transition', before: previous, after: sourceTransition,
    }));
    inverseCommands.push(Object.freeze({
      kind: 'presentation.setSlideTransition',
      slideId: slide.id,
      transition: previous ? structuredClone(previous) : null,
    }));
    return Object.freeze({
      ...slide,
      transition: sourceTransition ? Object.freeze(structuredClone(sourceTransition)) : undefined,
      meta: dirtyNodeMeta(slide.meta),
    });
  });
  if (changes.length === 0) return noChange(ast);

  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        slides: Object.freeze(slides),
      }),
      dirtyNodeIds: Object.freeze([...dirtyNodeIds]),
      dirtyFields,
    }),
    changed: true,
    changedNodeIds: Object.freeze(changes.map(({ nodeId }) => nodeId)),
    structuralChanges: Object.freeze(changes),
    inverse: Object.freeze({
      kind: 'document.batch',
      commands: Object.freeze(inverseCommands),
    }),
  });
}

function targetIds(value, sourceSlideId) {
  if (!Array.isArray(value) || value.length === 0) {
    throw new TypeError('PPTX transition targetSlideIds must be a non-empty array');
  }
  const ids = value.map((slideId, index) => requiredId(slideId, `targetSlideIds[${index}]`));
  if (new Set(ids).size !== ids.length) {
    throw new TypeError('PPTX transition targetSlideIds must be unique');
  }
  if (ids.includes(sourceSlideId)) {
    throw new TypeError('PPTX transition target slides must not include the source slide');
  }
  return ids;
}

function requiredId(value, label) {
  if (typeof value !== 'string' || value.length === 0) {
    throw new TypeError(`PPTX ${label} must be a non-empty string`);
  }
  return value;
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
