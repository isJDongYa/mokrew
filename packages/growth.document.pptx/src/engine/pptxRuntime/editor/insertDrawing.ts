// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  applyPptxAddAudioEdit, applyPptxAddChartEdit, applyPptxAddConnectorEdit, applyPptxAddShapeEdit,
  applyPptxAddTableEdit, applyPptxAddTextShapeEdit, applyPptxAddVideoEdit,
} from '../presentation/editorShapesMedia.js';
import { applyPptxAddAttachmentEdit } from '../presentation/editorEmbeddedObject.js';
import { applyPptxAddInkEdit } from '../presentation/slideInk.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { retainPptxCompatibilityBranches } from '../presentation/compatibilityWriteback.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

const writers = new Map([
  ['presentation.addTextShape', applyPptxAddTextShapeEdit],
  ['presentation.addShape', applyPptxAddShapeEdit],
  ['presentation.addConnector', applyPptxAddConnectorEdit],
  ['presentation.addTable', applyPptxAddTableEdit],
  ['presentation.addChart', applyPptxAddChartEdit],
  ['presentation.addAttachment', applyPptxAddAttachmentEdit],
  ['presentation.addInk', applyPptxAddInkEdit],
  ['presentation.addVideo', applyPptxAddVideoEdit],
  ['presentation.addAudio', applyPptxAddAudioEdit],
]);
export const isPptxDrawingInsertion = kind => writers.has(kind);

export function insertPptxDrawing(previous, ast, command) {
  const before = ast.presentation.slides.find(slide => slide.id === command.slideId);
  if (!before) throw new Error('PPTX slide was not found: ' + command.slideId);
  const entries = new Map(previous);
  const affectedParts = writers.get(command.kind)(entries, command);
  retainPptxCompatibilityBranches(previous, entries);
  validatePptxPackageForSave(entries);
  const updated = parsePptxPresentationAst(entries);
  const slide = updated.presentation.slides.find(item => item.id === command.slideId);
  const existing = new Set(before.elements.map(shape => shape.id));
  const shape = slide.elements.find(item => !existing.has(item.id));
  if (!shape) throw new Error('PPTX inserted drawing has no native identity');
  const meta = createNodeMeta({ ...updated.meta, dirtyState: 'modified' });
  const parentNodeId = 'pptx:slide:' + slide.id;
  const nodeId = 'pptx:shape:' + slide.id + ':' + shape.id;
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  const changedParts = affectedParts ?? [...entries].filter(([part, bytes]) => previous.get(part) !== bytes).map(([part]) => part);
  return { entries,
    ast: Object.freeze({ ...updated, meta, dirtyNodeIds: changedNodeIds, presentation: Object.freeze({ ...updated.presentation, meta }) }),
    result: Object.freeze({
      changed: true, changedNodeIds, changedParts: Object.freeze(changedParts),
      structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId, parentNodeId })]),
      inverse: Object.freeze({ kind: shape.type === 'ink' ? 'presentation.eraseInk' : 'presentation.deleteShape', slideId: slide.id, shapeId: shape.id }),
    }),
  };
}
