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
import { omitUndefined, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { createPptxSlideFooterMarkup, setPptxSlideFooterText } from '../ast/slideFooter.js';
import { addPptxAstDrawing } from './addDrawing.js';
import { deletePptxAstShape } from './deleteShape.js';
import { editPptxAstTextRange } from './textRange.js';

export function editPptxSlideFooter(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const { slideId, showNumber, footer, date, dateAutomatic } = command;
  const index = ast.presentation.slides.findIndex((slide: PresentationSlide) => slide.id === slideId);
  if (index < 0) throw new Error('PPTX slide was not found: ' + slideId);
  if (showNumber !== undefined && typeof showNumber !== 'boolean') throw new TypeError('Invalid PPTX slide number setting');
  if (footer !== undefined && footer !== null && (typeof footer !== 'string' || !footer.trim() || footer.length > 512
    || /[\x00-\x1f]/u.test(footer))) throw new TypeError('PPTX footer must contain 1–512 printable characters');
  if (date !== undefined && date !== null && (typeof date !== 'string' || !date.trim() || date.length > 128
    || /[\x00-\x1f]/u.test(date))) throw new TypeError('PPTX footer date must contain 1–128 printable characters');
  if (dateAutomatic !== undefined && (typeof dateAutomatic !== 'boolean' || typeof date !== 'string'))
    throw new TypeError('PPTX automatic date requires a cached date value');
  const slide = itemAt(ast.presentation.slides, index);
  const layout = ast.presentation.layouts.find((item) => item.partPath === slide.layout?.partPath);
  const master = ast.presentation.masters.find((item) => item.partPath === slide.master?.partPath);
  const { width, height } = ast.presentation.slideSize;
  type FooterChange = ReturnType<typeof deletePptxAstShape> | ReturnType<typeof editPptxAstTextRange> | ReturnType<typeof addPptxAstDrawing>;
  const changed: Extract<FooterChange,{ structuralChanges: readonly object[] }>[] = [];
  let current = ast;
  const pageNumber = showNumber === undefined ? undefined : showNumber ? String(ast.presentation.properties.firstSlideNumber + index) : null;
  for (const [field, value] of [['sldNum', pageNumber], ['ftr', footer], ['dt', date]] as const) {
    if (value === undefined) continue;
    const existing = slide.elements.find((item: PresentationDrawing) => item.placeholder?.type === field && item.type === 'shape');
    let result: FooterChange | undefined;
    if (value === null) {
      if (existing) result = deletePptxAstShape(current, { kind: 'presentation.deleteShape', ...optionalField('slideId', slideId), shapeId: existing.id });
    } else if (existing) {
      const runs = existing.textBody?.paragraphs.flatMap(paragraph => paragraph.runs) ?? [];
      if (field === 'sldNum' ? runs.some(run => run.fieldType === 'slidenum')
        : existing.text === value && (field !== 'dt' || runs.some(run => run.fieldType?.startsWith('datetime')) === Boolean(dateAutomatic))) continue;
      result = editPptxAstTextRange(current, { kind: command.kind, ...optionalField('slideId', slideId), shapeId: existing.id }, sourceEntries,
        (body, profile) => setPptxSlideFooterText(body, profile, field, value, dateAutomatic));
    } else {
      const numbered = field === 'sldNum';
      const inherited = [...(layout?.effectiveElements ?? layout?.elements ?? []), ...(master?.elements ?? [])]
        .find(item => item.placeholder?.type === field && item.bounds?.width && item.bounds?.height);
      const bounds = inherited?.bounds ?? {
        x: Math.round(width * (numbered ? .86 : field === 'dt' ? .06 : .32)), y: Math.round(height * .9),
        width: Math.round(width * (numbered ? .09 : field === 'dt' ? .24 : .52)), height: Math.round(height * .075),
      };
      result = addPptxAstDrawing(current, omitUndefined({ kind: command.kind, slideId, field, value, bounds,
        dateAutomatic, placeholderIndex: inherited?.placeholder?.index }), sourceEntries, createPptxSlideFooterMarkup);
    }
    if (result?.changed && 'structuralChanges' in result) {
      current = result.ast;
      changed.push(result);
    }
  }
  return Object.freeze({ ast: current, changed: Boolean(changed.length), reportChangedParts: Boolean(changed.length),
    changedNodeIds: Object.freeze([...new Set(changed.flatMap<string>(item => item.changedNodeIds))]),
    structuralChanges: Object.freeze(changed.flatMap<{kind:string; nodeId?:string; property?:string}>(item => item.structuralChanges)),
    ...(changed.some(item => 'textRelationshipsRemoved' in item && item.textRelationshipsRemoved) ? { textRelationshipsRemoved: true } : {}),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}
