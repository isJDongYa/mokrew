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
import { optionalField, omitUndefined, isList } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { type ProjectedTransition as Transition, copyPptxTransitionMarkup, emptyPptxTransitionMarkup, projectPptxTransitionMarkup } from './transitionMarkup.js';

export function applyPptxAstSlideTransition(ast: PresentationSnapshot, command: PresentationEdit) {
  const sourceSlideId = requiredId(command.sourceSlideId, 'sourceSlideId');
  const sourceSlide = ast.presentation.slides.find(({ id }: { id: string }) => id === sourceSlideId);
  if (!sourceSlide) throw new Error(`PPTX slide was not found: ${sourceSlideId}`);
  const targetSlideIds = targetIds(command.targetSlideIds, sourceSlideId);
  const slidesById = new Map(ast.presentation.slides.map(slide => [slide.id, slide]));
  for (const slideId of targetSlideIds) {
    if (!slidesById.has(slideId)) throw new Error(`PPTX slide was not found: ${slideId}`);
  }

  const sourceMarkup = sourceSlide.transitionMarkup ?? emptyPptxTransitionMarkup(ast, sourceSlide);
  const targetSet = new Set(targetSlideIds);
  const changes: {kind: string; nodeId: string; property: string; before?: Transition; after?: Transition}[] = [];
  const inverseCommands: {kind: string; slideId: string; transition: Transition | null}[] = [];
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  let dirtyFields = ast.dirtyFields;
  const slides = ast.presentation.slides.map(slide => {
    if (!targetSet.has(slide.id)) return slide;
    const currentMarkup = slide.transitionMarkup ?? emptyPptxTransitionMarkup(ast, slide);
    const transitionMarkup = copyPptxTransitionMarkup(sourceMarkup, currentMarkup);
    if (JSON.stringify(currentMarkup.containers) === JSON.stringify(transitionMarkup.containers)
      && JSON.stringify(currentMarkup.relationships) === JSON.stringify(transitionMarkup.relationships)
      && JSON.stringify(currentMarkup.scope) === JSON.stringify(transitionMarkup.scope)) return slide;
    const { transition, transitionFallback } = projectPptxTransitionMarkup(transitionMarkup);
    const nodeId = `pptx:slide:${slide.id}`;
    const previous = slide.transition;
    dirtyNodeIds.add(nodeId);
    dirtyFields = addDirtyFields(dirtyFields, nodeId, ['transition']);
    changes.push(Object.freeze({
      kind: 'property', nodeId, property: 'transition', ...optionalField('before', previous), ...optionalField('after', transition),
    }));
    inverseCommands.push(Object.freeze({
      kind: 'presentation.setSlideTransition',
      slideId: slide.id,
      transition: previous ? structuredClone(previous) : null,
    }));
    return Object.freeze(omitUndefined({
      ...slide,
      transitionMarkup,
      transition,
      transitionFallback,
      meta: dirtyNodeMeta(slide.meta),
    }));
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
    reportChangedParts: true,
    changedNodeIds: Object.freeze(changes.map(({ nodeId }) => nodeId)),
    structuralChanges: Object.freeze(changes),
    inverse: Object.freeze({
      kind: 'document.batch',
      commands: Object.freeze(inverseCommands),
    }),
  });
}

function targetIds(value: readonly string[] | undefined, sourceSlideId: string) {
  if (!isList(value) || value.length === 0) {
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

function requiredId(value: string | undefined, label: string) {
  if (typeof value !== 'string' || value.length === 0) {
    throw new TypeError(`PPTX ${label} must be a non-empty string`);
  }
  return value;
}

function addDirtyFields(current: PresentationSnapshot['dirtyFields'], nodeId: string, fields: string[]) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta>) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
