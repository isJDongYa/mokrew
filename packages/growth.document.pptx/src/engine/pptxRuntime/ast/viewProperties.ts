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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { currentPptxView } from './slideViewport.js';
import { validatePptxViewProperties } from '../presentation/viewProperties.js';
import { assignPptxSlideGuideIds, assertPptxSlideGuidesUnlocked } from '../presentation/slideGuides.js';

export function setPptxAstViewProperties(ast: PresentationSnapshot, command: PresentationEdit) {
  const previous = ast.presentation.viewProperties;
  if (previous.conflictingRecommendation && command.readOnlyRecommended !== undefined
      && command.readOnlyRecommended !== previous.readOnlyRecommended) throw new Error('Ambiguous PPTX read-only recommendation');
  const validated = validatePptxViewProperties({ ...previous, ...command });
  function updateGuides(key: 'guides' | 'notesGuides', extended = false) {
    const byId = new Map(previous[key].flatMap(guide => guide.id === undefined ? [] : [[guide.id, guide] as const]));
    const edited = validated[key].map((guide) => {
      const old = guide.id === undefined ? undefined : byId.get(guide.id);
      if (!old || guide.colorSourceId === undefined || guide.colorSourceId !== old.colorSourceId
        || guide.color === old.color && guide.transparency === old.transparency) return guide;
      const { colorSourceId: _source, ...colorChange } = guide;
      return colorChange;
    });
    // Retain the precision of an existing unit-bearing guide when the
    // command only changes the grid or another independent view setting.
    if (command[key] === undefined) return previous[key];
    const next = assignPptxSlideGuideIds(edited, [...byId.keys()], extended);
    assertPptxSlideGuidesUnlocked(previous[key], next);
    return next;
  }
  const guides = updateGuides('guides', previous.extendedGuides);
  const notesGuides = updateGuides('notesGuides', previous.extendedNotesGuides);
  const value = Object.freeze({ ...previous, ...currentPptxView(previous, { ...optionalField('zoomPercent', command.zoomPercent), ...optionalField('paneLayout', command.paneLayout) }), ...freezeViewProperties({ ...validated, guides, notesGuides }),
    ...(notesGuides.some((guide) => guide.id !== undefined) ? { extendedNotesGuides: true } : {}),
    ...(guides.some((guide) => guide.id !== undefined) ? { extendedGuides: true } : {}) });
  if (JSON.stringify(previous) === JSON.stringify(value)) {
    return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
  }
  const nodeId = 'pptx:presentation:view-properties';
  const rootMeta = dirtyNodeMeta(ast.meta);
  const changes = (['readOnlyRecommended', 'lastView', 'showNotesGuides', 'notesGuides', 'showGuides', 'snapToGrid', 'snapToObjects', 'gridSpacing', 'guides', 'slideViewport', 'normalView'] as const)
    .filter(field => JSON.stringify(previous[field]) !== JSON.stringify(value[field]));
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        viewProperties: value,
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: Object.freeze({
        ...ast.dirtyFields,
        [nodeId]: Object.freeze([...new Set([...(ast.dirtyFields?.[nodeId] ?? []), ...changes])]),
      }),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property',
      nodeId: 'pptx:presentation',
      property: 'viewProperties',
      before: previous,
      after: value,
    })]),
    inverse: Object.freeze({ kind: 'presentation.setViewProperties', ...previous }),
  });
}

function freezeViewProperties(value: Omit<ReturnType<typeof validatePptxViewProperties>, 'guides' | 'notesGuides'> & {
  guides: readonly import('../presentation/slideGuides.js').PptxSlideGuide[];
  notesGuides: readonly import('../presentation/slideGuides.js').PptxSlideGuide[];
}) {
  return Object.freeze({
    readOnlyRecommended: value.readOnlyRecommended,
    lastView: value.lastView,
    showNotesGuides: value.showNotesGuides,
    notesGuides: Object.freeze(value.notesGuides.map((guide) => Object.freeze({ ...guide }))),
    showGuides: value.showGuides,
    snapToGrid: value.snapToGrid,
    snapToObjects: value.snapToObjects,
    gridSpacing: Object.freeze({ ...value.gridSpacing }),
    guides: Object.freeze(value.guides.map((guide) => Object.freeze({ ...guide }))),
  });
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta>) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
