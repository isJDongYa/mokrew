// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { validateOfficeChartSeries } from '@mokrew/document/drawing/chart-creation';
import { allocatePptxChartParts, createPptxChartDrawing } from '../ast/chartInsertion.js';
import { nonemptyString } from '../presentation/editorXmlSupport.js';
import { pptxContentPlacement, putPptxContentDrawing, withoutPptxPlaceholderShapeEdits, withPptxContentPlaceholder } from './placeholderContent.js';

export function addPptxAstChart(ast, command) {
  const slide = ast.presentation.slides.find(item => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const placement = pptxContentPlacement(ast, slide, command, 'chart');
  const { id, bounds, placeholder } = placement;
  const { chartType, title = '' } = command;
  if (!['bar', 'line', 'pie'].includes(chartType)) throw new TypeError('Office chart type is unsupported: ' + chartType);
  if (typeof title !== 'string') throw new TypeError('Office chart title must be a string');
  const series = Object.freeze(validateOfficeChartSeries(command.series).map(item => Object.freeze({
    name: item.name, categories: Object.freeze(item.categories), values: Object.freeze(item.values),
  })));
  if (series.length * 2 > 16_384 || series.some(item => item.values.length > 1_048_575)) {
    throw new RangeError('Office chart data does not fit an embedded worksheet');
  }
  const baseline = new Set((ast.source.relationshipSets.find(set => set.sourcePart === slide.partPath)?.relationships ?? [])
    .map(relation => relation.id));
  const stem = `rIdMokrewChart${slide.id}_${id}`;
  let relationshipId = stem;
  for (let suffix = 1; baseline.has(relationshipId); suffix++) relationshipId = stem + '_' + suffix;
  const insertion = Object.freeze({
    kind: 'insertChart', slideId: slide.id, shapeId: id, relationshipId, workbookRelationshipId: 'rId1',
    ...allocatePptxChartParts(ast.source, slide.id, id), bounds,
    ...(placeholder ? { placeholder } : {}),
    name: command.name === undefined ? `Chart ${id}` : nonemptyString(command.name, 'name'),
    seed: Object.freeze({ chartType, title, series, strict: ast.source.conformance === 'strict' }),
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
      slides: Object.freeze(ast.presentation.slides.map(item => item === slide ? updated : item)),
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
