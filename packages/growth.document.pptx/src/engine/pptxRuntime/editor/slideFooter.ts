// @ts-nocheck
import { createPptxSlideFooterMarkup, setPptxSlideFooterText } from '../ast/slideFooter.js';
import { addPptxAstDrawing } from './addDrawing.js';
import { deletePptxAstShape } from './deleteShape.js';
import { editPptxAstTextRange } from './textRange.js';

export function editPptxSlideFooter(ast, command, sourceEntries) {
  const { slideId, showNumber, footer } = command;
  const index = ast.presentation.slides.findIndex(slide => slide.id === slideId);
  if (index < 0) throw new Error('PPTX slide was not found: ' + slideId);
  if (showNumber !== undefined && typeof showNumber !== 'boolean') throw new TypeError('Invalid PPTX slide number setting');
  if (footer !== undefined && footer !== null && (typeof footer !== 'string' || !footer.trim() || footer.length > 512
    || /[\x00-\x1f]/u.test(footer))) throw new TypeError('PPTX footer must contain 1–512 printable characters');
  const slide = ast.presentation.slides[index];
  const layout = ast.presentation.layouts.find(item => item.partPath === slide.layout?.partPath);
  const master = ast.presentation.masters.find(item => item.partPath === slide.master?.partPath);
  const { width, height } = ast.presentation.slideSize;
  const changed = [];
  let current = ast;
  const pageNumber = showNumber === undefined ? undefined : showNumber ? String(ast.presentation.properties.firstSlideNumber + index) : null;
  for (const [field, value] of [['sldNum', pageNumber], ['ftr', footer]]) {
    if (value === undefined) continue;
    const existing = slide.elements.find(item => item.placeholder?.type === field && item.type === 'shape');
    let result;
    if (value === null) {
      if (existing) result = deletePptxAstShape(current, { kind: 'presentation.deleteShape', slideId, shapeId: existing.id });
    } else if (existing) {
      if (field === 'sldNum' ? existing.textBody?.paragraphs.some(paragraph => paragraph.runs.some(run => run.fieldType === 'slidenum'))
        : existing.text === value) continue;
      result = editPptxAstTextRange(current, { kind: command.kind, slideId, shapeId: existing.id }, sourceEntries,
        (body, profile) => setPptxSlideFooterText(body, profile, field, value));
    } else {
      const numbered = field === 'sldNum';
      const inherited = [...(layout?.effectiveElements ?? layout?.elements ?? []), ...(master?.elements ?? [])]
        .find(item => item.placeholder?.type === field && item.bounds?.width && item.bounds?.height);
      const bounds = inherited?.bounds ?? {
        x: Math.round(width * (numbered ? .86 : .07)), y: Math.round(height * .9),
        width: Math.round(width * (numbered ? .09 : .76)), height: Math.round(height * .075),
      };
      result = addPptxAstDrawing(current, { kind: command.kind, slideId, field, value, bounds,
        placeholderIndex: inherited?.placeholder.index }, sourceEntries, createPptxSlideFooterMarkup);
    }
    if (result?.changed) {
      current = result.ast;
      changed.push(result);
    }
  }
  return Object.freeze({ ast: current, changed: Boolean(changed.length), reportChangedParts: Boolean(changed.length),
    changedNodeIds: Object.freeze([...new Set(changed.flatMap(item => item.changedNodeIds))]),
    structuralChanges: Object.freeze(changed.flatMap(item => item.structuralChanges)),
    ...(changed.some(item => item.textRelationshipsRemoved) ? { textRelationshipsRemoved: true } : {}),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}
