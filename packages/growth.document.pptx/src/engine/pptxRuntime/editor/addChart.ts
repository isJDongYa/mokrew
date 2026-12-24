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
import type { PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { newPptxChartSpec } from '../ast/chartSpecification.js';
import { allocatePptxChartParts, createPptxChartDrawing } from '../ast/chartInsertion.js';
import { nonemptyString } from '../presentation/editorXmlSupport.js';
import { pptxContentPlacement, putPptxContentDrawing, withoutPptxPlaceholderShapeEdits, withPptxContentPlaceholder } from './placeholderContent.js';

export function addPptxAstChart(ast: PresentationSnapshot, command: PresentationEdit) {
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const placement = pptxContentPlacement(ast, slide, command, 'chart');
  const { id, bounds, placeholder } = placement;
  const seed = newPptxChartSpec(command, ast.source.conformance === 'strict');
  const baseline = new Set((ast.source.relationshipSets.find((set) => set.sourcePart === slide.partPath)?.relationships ?? [])
    .map((relation) => relation.id));
  const stem = `rIdMokrewChart${slide.id}_${id}`;
  let relationshipId = stem;
  for (let suffix = 1; baseline.has(relationshipId); suffix++) relationshipId = stem + '_' + suffix;
  const insertion = Object.freeze({
    kind: 'insertChart', slideId: slide.id, shapeId: id, relationshipId, workbookRelationshipId: 'rId1',
    ...allocatePptxChartParts(ast.source, slide.id, id), bounds,
    ...(placeholder ? { placeholder } : {}),
    name: command.name === undefined ? `Chart ${id}` : nonemptyString(command.name, 'name'),
    seed,
  });
  const shape = withPptxContentPlaceholder(createPptxChartDrawing(insertion), placement);
  const updated = Object.freeze({
    ...slide, elements: putPptxContentDrawing(slide.elements, shape, placement),
    directElements: putPptxContentDrawing(slide.directElements ?? slide.elements, shape, placement),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }),
  });
  const rootMeta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = shape.meta.nodeId;
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta: rootMeta, presentation: Object.freeze({ ...ast.presentation, meta: rootMeta,
      slides: Object.freeze(ast.presentation.slides.map((item: PresentationSlide) => item === slide ? updated : item)),
    }), ...withoutPptxPlaceholderShapeEdits(ast, slide.id, placement),
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]) }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze(placeholder
      ? { kind: 'property', nodeId, property: 'type', before: 'shape', after: 'chart' }
      : { kind: 'insert', nodeId, parentNodeId, position: slide.elements.length })]),
    inverse: Object.freeze(placeholder ? { kind: 'pptx.internal.restore', commandKind: command.kind }
      : { kind: 'presentation.deleteShape', slideId: slide.id, shapeId: id }),
  });
}
