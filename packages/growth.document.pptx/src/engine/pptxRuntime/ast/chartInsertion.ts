import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { newChartWorkbookAst, officeChartSeriesReferences } from '@mokrew/document/drawing/chart-creation';
import type { OfficeChartSeriesData } from '@mokrew/document/drawing/chart-creation';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { canUsePptxLogScale } from './chartAppearance.js';
import { withChartCache } from './chartSources.js';

export type PptxNewChart = Readonly<{
  chartType: 'bar' | 'line' | 'pie';
  title: string;
  series: readonly OfficeChartSeriesData[];
  strict: boolean;
}>;
export type PptxChartInsertion = Readonly<{
  kind: 'insertChart'; slideId: string; shapeId: string;
  bounds: Readonly<{ x: number; y: number; width: number; height: number }>;
  placeholder?: Readonly<{ id: string; rotation?: number; flipHorizontal?: boolean; flipVertical?: boolean }>;
  name: string; relationshipId: string; workbookRelationshipId: string;
  chartPart: string; workbookPart: string; seed: PptxNewChart;
}>;
type Source = Readonly<{
  presentationPart: string;
  parts: readonly Readonly<{ partPath: string }>[];
}>;

export function allocatePptxChartParts(source: Source, slideId: string, shapeId: string) {
  const root = posix.dirname(source.presentationPart);
  const parts = new Set(source.parts.map(part => part.partPath.toLowerCase()));
  const base = `mokrew-chart-${slideId}-${shapeId}`;
  for (let version = 0; ; version++) {
    const name = version ? base + '-' + version : base;
    const chartPart = posix.join(root, 'charts', name + '.xml');
    const chartRelationships = posix.join(root, 'charts', '_rels', name + '.xml.rels');
    const workbookPart = posix.join(root, 'embeddings', name + '.xlsx');
    if ([chartPart, chartRelationships, workbookPart].every(part => !parts.has(part.toLowerCase()))) {
      return { chartPart, workbookPart };
    }
  }
}

export function createPptxChartDrawing(insertion: PptxChartInsertion) {
  const { slideId, shapeId, name, bounds, relationshipId, workbookRelationshipId, chartPart, workbookPart, seed } = insertion;
  const { chartType, title } = seed;
  const series = Object.freeze(seed.series.map((item, index) => {
    const refs = officeChartSeriesReferences(index, item.values.length);
    return Object.freeze({
      index, order: index, name: item.name, categories: item.categories, values: item.values, bubbleSizes: Object.freeze([]),
      nameFormula: refs.name, categoryFormula: refs.categories, valueFormula: refs.values,
      sources: Object.freeze({
        name: withChartCache({ kind: 'strRef', formula: refs.name }, [item.name]),
        categories: withChartCache({ kind: 'strRef', formula: refs.categories }, item.categories),
        values: withChartCache({ kind: 'numRef', formula: refs.values }, item.values),
      }),
    });
  }));
  const scale = Object.freeze({});
  const axisTitles = Object.freeze({ category: '', value: '' });
  const axisTitleTargets = Object.freeze({
    category: Object.freeze({ id: '100001', textEditable: true }),
    value: Object.freeze({ id: '100002', textEditable: true }),
  });
  const appearance = chartType === 'pie' ? undefined : Object.freeze({
    plot: chartType === 'bar' ? 'column' : 'line', valueAxisId: '100002', valueAxisHasScaling: true,
    titlePresent: true, titleEditable: true,
    canAddSeries: seed.series.length === 1, canSetStyle: true, canFilterSeries: !seed.strict && seed.series.length > 1,
    axisTitles, axisTitleLayouts: Object.freeze({}), axisTitleTargets, scale, logScaleAllowed: canUsePptxLogScale(series, scale),
    series: Object.freeze(series.map(item => Object.freeze({
      index: item.index, indices: Object.freeze(item.values.map((_, index) => index)), points: Object.freeze([]),
    }))),
  });
  const axes = !appearance ? {} : { axes: Object.freeze([
    Object.freeze({ type: 'category', id: '100001', crossAxisId: '100002', position: 'bottom', hidden: false, reversed: false }),
    Object.freeze({ type: 'value', id: '100002', crossAxisId: '100001', position: 'left', hidden: false, reversed: false }),
  ]) };
  return Object.freeze({
    type: 'chart', id: shapeId, name, title, chartType, bounds,
    graphicUri: seed.strict ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart,
    locks: Object.freeze({}), rotation: 0, flipHorizontal: false, flipVertical: false, transformExplicit: true,
    relationshipId, partPath: chartPart, sourceWorkbook: Object.freeze({
      kind: 'embedded', relationshipId: workbookRelationshipId, partPath: workbookPart,
    }),
    chartAppearance: appearance, ...axes, series, editableData: true, canChangeChartType: chartType !== 'pie',
    chartSeed: seed, workbookAst: newChartWorkbookAst(seed.series),
    meta: createNodeMeta({ nodeId: `pptx:shape:${slideId}:${shapeId}`, dirtyState: 'created' }),
  });
}
