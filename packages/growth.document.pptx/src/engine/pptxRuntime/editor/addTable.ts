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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { createPptxTableShape } from '../ast/tableCreation.js';
import { pptxTableThemeColors } from '../presentation/drawingModel.js';
import { nonemptyString } from '../presentation/editorXmlSupport.js';
import { pptxContentPlacement, putPptxContentDrawing, withoutPptxPlaceholderShapeEdits, withPptxContentPlaceholder } from './placeholderContent.js';

export function addPptxAstTable(ast: PresentationSnapshot, command: PresentationEdit) {
  const slideIndex = ast.presentation.slides.findIndex((slide: PresentationSlide) => slide.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const placement = pptxContentPlacement(ast, slide, command, 'table');
  const { id, bounds, placeholder } = placement;
  const name = command.name === undefined ? `Table ${id}` : nonemptyString(command.name, 'name');
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:shape:${slide.id}:${id}`;
  const scheme = command.headerScheme;
  let headerFill: Readonly<{ kind: "solid"; scheme: string; color: string }> | undefined;
  if (scheme !== undefined) {
    if (typeof scheme !== 'string' || !/^accent[1-6]$/u.test(scheme)) throw new TypeError('Invalid PPTX table header accent');
    const color = pptxTableThemeColors(slide.theme)[scheme];
    if (!color) throw new Error('The selected table header color is unavailable in this theme');
    headerFill = Object.freeze({kind:'solid',scheme,color});
  }
  const table = withPptxContentPlaceholder(Object.freeze({
    ...createPptxTableShape(id, name, bounds, command.rows, command.columns, command.cells,
      ast.source.conformance === 'strict',headerFill),
    meta: createNodeMeta({ nodeId, dirtyState: 'created' }),
  }), placement);
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide, elements: putPptxContentDrawing(slide.elements, table, placement),
    directElements: putPptxContentDrawing(slide.directElements ?? slide.elements, table, placement),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }),
  });
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  const insertion = Object.freeze({ kind: 'insertTable', slideId: slide.id, shapeId: id, table, ...(placeholder ? { placeholder } : {}) });
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta, presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      ...withoutPptxPlaceholderShapeEdits(ast, slide.id, placement),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze(placeholder
      ? { kind: 'property', nodeId, property: 'type', before: 'shape', after: 'table' }
      : { kind: 'insert', nodeId, parentNodeId, position: slide.elements.length })]),
    inverse: Object.freeze(placeholder ? { kind: 'pptx.internal.restore', commandKind: command.kind }
      : { kind: 'presentation.deleteShape', slideId: slide.id, shapeId: id }),
  });
}
