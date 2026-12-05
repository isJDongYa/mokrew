// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { applyPptxShapeStructureEdit } from '../presentation/editorShapesMedia.js';
import { applyPptxShapeTransformEdit } from '../presentation/editorTextTransition.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

export const pptxGroupCommands = new Set(['presentation.groupShapes', 'presentation.ungroupShape']);

export function editPptxShapeGroups(previous, ast, command) {
  const slide = ast.presentation.slides.find(item => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const entries = new Map(previous);
  const grouping = command.kind === 'presentation.groupShapes';
  const flatten = items => items.flatMap(item => [item, ...flatten(item.children ?? [])]);
  const previousShapes = flatten(slide.elements);
  if (grouping && Array.isArray(command.shapeIds)) {
    for (const id of command.shapeIds) {
      const shape = previousShapes.find(item => item.id === id);
      if (shape && !shape.transformExplicit && shape.bounds.width > 0 && shape.bounds.height > 0) {
        applyPptxShapeTransformEdit(entries, {
          kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: id,
          bounds: shape.bounds, rotation: shape.rotation, flipHorizontal: shape.flipHorizontal, flipVertical: shape.flipVertical,
        }, { validateLocks: false });
      }
    }
  }
  applyPptxShapeStructureEdit(entries, command);
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const current = next.presentation.slides.find(item => item.id === slide.id);
  const previousIds = new Set(previousShapes.map(item => item.id));
  const id = grouping ? flatten(current.elements).find(item => !previousIds.has(item.id))?.id : command.shapeId;
  if (!id) throw new Error('PPTX grouping transaction produced no group identity');
  const nodeId = 'pptx:shape:' + slide.id + ':' + id;
  const slideNodeId = 'pptx:slide:' + slide.id;
  const meta = createNodeMeta({ ...next.meta, dirtyState: 'modified' });
  const ids = grouping ? command.shapeIds : previousShapes.find(item => item.id === id)?.children?.map(item => item.id) ?? [];
  const changedNodeIds = Object.freeze([slideNodeId, nodeId, ...ids.map(child => 'pptx:shape:' + slide.id + ':' + child)]);
  return {
    entries,
    ast: Object.freeze({ ...next, meta, dirtyNodeIds: changedNodeIds, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({
      changed: true, changedNodeIds, changedParts: Object.freeze([slide.partPath]),
      structuralChanges: Object.freeze([Object.freeze({ kind: grouping ? 'insert' : 'delete', nodeId, parentNodeId: slideNodeId })]),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}
