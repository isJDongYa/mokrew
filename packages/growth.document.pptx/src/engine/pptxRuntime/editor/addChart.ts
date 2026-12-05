// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { validateOfficeChartSeries } from '@mokrew/document/drawing/chart-creation';
import { allocatePptxChartParts, createPptxChartDrawing } from '../ast/chartInsertion.js';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import { nonemptyString, validateBounds } from '../presentation/editorXmlSupport.js';

export function addPptxAstChart(ast, command) {
  const slide = ast.presentation.slides.find(item => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const id = allocatePptxSlideShapeId(ast, slide, command.shapeId);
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
    ...allocatePptxChartParts(ast.source, slide.id, id), bounds: validateBounds(command.bounds),
    name: command.name === undefined ? `Chart ${id}` : nonemptyString(command.name, 'name'),
    seed: Object.freeze({ chartType, title, series, strict: ast.source.conformance === 'strict' }),
  });
  const shape = createPptxChartDrawing(insertion);
  const updated = Object.freeze({
    ...slide, elements: Object.freeze([...slide.elements, shape]),
    directElements: Object.freeze([...(slide.directElements ?? slide.elements), shape]),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }),
  });
  const rootMeta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = shape.meta.nodeId;
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta: rootMeta, presentation: Object.freeze({ ...ast.presentation, meta: rootMeta,
      slides: Object.freeze(ast.presentation.slides.map(item => item === slide ? updated : item)),
    }), dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]) }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId, parentNodeId, position: slide.elements.length })]),
    inverse: Object.freeze({ kind: 'presentation.deleteShape', slideId: slide.id, shapeId: id }),
  });
}
