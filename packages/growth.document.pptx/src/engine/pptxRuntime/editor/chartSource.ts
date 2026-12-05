// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { applyPptxChartSourceEdit } from '../presentation/editorChart.js';
import { isPptxChartAppearanceEdit } from '../presentation/chartAppearance.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

export const isPptxChartSourceEdit = kind => kind === 'presentation.setChartType' || kind === 'presentation.setChartSeriesSource'
  || kind === 'presentation.addChartSeries' || isPptxChartAppearanceEdit(kind);

export function editPptxChartSource(previousEntries, previousAst, command) {
  const entries = new Map(previousEntries);
  const affected = applyPptxChartSourceEdit(entries, command);
  if (!affected.length) {
    return { entries: previousEntries, ast: previousAst, result: Object.freeze({ changed: false }) };
  }
  validatePptxPackageForSave(entries);
  const updated = parsePptxPresentationAst(entries);
  const nodeId = 'pptx:shape:' + command.slideId + ':' + command.shapeId;
  const meta = createNodeMeta({ ...updated.meta, dirtyState: 'modified' });
  const dirtyNodeIds = Object.freeze([nodeId]);
  return {
    entries,
    ast: Object.freeze({ ...updated, meta, dirtyNodeIds, presentation: Object.freeze({ ...updated.presentation, meta }) }),
    result: Object.freeze({
      changed: true,
      changedNodeIds: dirtyNodeIds,
      changedParts: Object.freeze(affected),
      structuralChanges: Object.freeze([Object.freeze({
        kind: 'property', nodeId, property: isPptxChartAppearanceEdit(command.kind) ? 'chartAppearance'
          : command.kind === 'presentation.setChartType' ? 'chartType' : command.kind === 'presentation.addChartSeries' ? 'chartSeries' : 'chartSeriesSource',
      })]),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}
