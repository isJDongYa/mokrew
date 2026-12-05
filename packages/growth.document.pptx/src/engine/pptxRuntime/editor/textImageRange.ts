// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  assertShapeUnlocked, firstChild, referencedPptxRelationshipIds, requiredShape, slideEditContext,
} from '../presentation/editorXmlSupport.js';
import { preparePptxTextRelationships, reconcilePptxTextRelationships } from '../presentation/editorTextTransition.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { mutatePptxTextMarkup } from './textRange.js';

export function editPptxTextImageRange(previous, ast, command) {
  const entries = new Map(previous);
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const body = firstChild(shape, 'txBody');
  if (!body) throw new Error('PPTX object has no text body');
  assertShapeUnlocked(shape, 'noTextEdit', 'text editing');
  const previousRelationshipIds = referencedPptxRelationshipIds(body);
  const relationshipPlan = preparePptxTextRelationships(context, [{ runs: [command.style] }]);
  const changed = mutatePptxTextMarkup(body, { ...context, partPath: context.slide.partPath, body }, command,
    relationshipPlan.paragraphs[0].runs[0]);
  if (!changed) return { entries: previous, ast, result: Object.freeze({ changed: false, changedNodeIds: [] }) };
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (previousRelationshipIds.size || relationshipPlan?.upsert.length) {
    reconcilePptxTextRelationships(context, previousRelationshipIds, relationshipPlan?.upsert ?? []);
  }
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...next.meta, dirtyState: 'modified' });
  const nodeId = 'pptx:shape:' + command.slideId + ':' + command.shapeId;
  const ids = Object.freeze([nodeId]);
  return {
    entries, ast: Object.freeze({ ...next, meta, dirtyNodeIds: ids, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({
      changed: true, changedNodeIds: ids, changedParts: Object.freeze([...new Set([...previous.keys(), ...entries.keys()])]
        .filter(part => previous.get(part) !== entries.get(part))),
      structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property: 'textBody' })]),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}
