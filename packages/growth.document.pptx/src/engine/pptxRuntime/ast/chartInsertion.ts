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
import { optionalField } from '@mokrew/contracts/field-values';
import { pptxSeriesColors } from '@mokrew/pptx-shared/pptx-chart-types';
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { newChartWorkbookAst, officeChartSeriesReferences } from '@mokrew/document/drawing/chart-creation';
import type { PptxNewChart } from './chartSpecification.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { canUsePptxLogScale, newPptxChartSeriesFilter } from './chartAppearance.js';
import { withChartCache } from './chartSources.js';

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
  const { chartType, title, xy, options } = seed;
  const series = Object.freeze(seed.series.map((item, index) => {
    const refs = officeChartSeriesReferences(index, item.values.length, chartType === 'bubble');
    return Object.freeze({
      index, order: index, name: item.name, categories: Object.freeze(item.categories.map(String)), values: item.values,
      ...(xy ? { xValues: item.categories } : {}), bubbleSizes: item.bubbleSizes ?? Object.freeze([]),
      ...(refs.bubbleSizes ? { bubbleFormula: refs.bubbleSizes } : {}),
      nameFormula: refs.name, categoryFormula: refs.categories, valueFormula: refs.values,
      sources: Object.freeze({
        name: withChartCache({ kind: 'strRef', formula: refs.name }, [item.name]),
        [xy ? 'xValues' : 'categories']: withChartCache({ kind: xy || chartType === 'stock' ? 'numRef' : 'strRef',
          formula: refs.categories }, item.categories),
        [xy ? 'yValues' : 'values']: withChartCache({ kind: 'numRef', formula: refs.values }, item.values),
        ...(item.bubbleSizes ? { bubbleSizes: withChartCache({ kind: 'numRef', ...optionalField('formula', refs.bubbleSizes) }, item.bubbleSizes) } : {}),
      }),
    });
  }));
  const y = seed.axes[1];
  const scale = Object.freeze(y?.minimum === undefined ? {} : { min: y.minimum, max: y.maximum });
  const axisTitles = Object.freeze({ category: '', value: '' });
  const axisTitleTargets = Object.freeze({
    category: Object.freeze({ id: '100001', textEditable: true }),
    value: Object.freeze({ id: '100002', textEditable: true }),
  });
  const simple = chartType === 'bar' && seed.direction !== 'bar' || chartType === 'line';
  const convertible = simple && !options.marker && options.grouping === (chartType === 'bar' ? 'clustered' : 'standard');
  const appearance: import('./chartAppearance.js').PptxChartAppearance | undefined = !simple ? undefined : Object.freeze({
    plot: chartType === 'bar' ? 'column' : 'line', valueAxisId: '100002', valueAxisHasScaling: true,
    titlePresent: true, titleEditable: true,
    canAddSeries: seed.series.length === 1 && (chartType === 'bar' ? options.grouping === 'clustered' : options.grouping === 'standard'), canSetStyle: true, canFilterSeries: !seed.strict && seed.series.length > 1,
    axisTitles, axisTitleLayouts: Object.freeze({}), axisTitleTargets, scale, logScaleAllowed: canUsePptxLogScale(series, scale),
    series: Object.freeze(series.map(item => Object.freeze({
      index: item.index, indices: Object.freeze(item.values.flatMap((v, index) => v === '' ? [] : [index])), points: Object.freeze([]),
      ...(options.marker ? { marker: Object.freeze({ symbol: options.marker, size: 6 }) } : {}),
    }))),
  });
  const axes = seed.axes.length ? { axes: seed.axes, plotAxisIds: Object.freeze(seed.axes.map(axis => axis.id)) } : {};
  return Object.freeze({
    type: 'chart', id: shapeId, name, title, chartType, bounds,
    graphicUri: seed.strict ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart,
    locks: Object.freeze({}), rotation: 0, flipHorizontal: false, flipVertical: false, transformExplicit: true,
    relationshipId, partPath: chartPart, sourceWorkbook: Object.freeze({
      kind: 'embedded', relationshipId: workbookRelationshipId, partPath: workbookPart,
    }),
    ...newPptxChartSeriesFilter(chartType, series.length, !!seed.strict, seed.direction === 'bar'),
    ...(appearance ? { chartAppearance: appearance } : {}), ...axes, series, editableData: true, canChangeChartType: convertible,
    ...(chartType==='area' || options.radarStyle==='filled' ? {
      seriesPaints:Object.freeze(Object.fromEntries(series.map(({index})=>[index,
        Object.freeze({ color:'#'+pptxSeriesColors[index % pptxSeriesColors.length] })]))),
    } : {}),
    ...(seed.direction === 'bar' ? { direction: 'bar' } : {}), plotOptions: options, displayBlanksAs: 'gap',
    chartSeed: seed, workbookAst: newChartWorkbookAst(seed.series),
    meta: createNodeMeta({ nodeId: `pptx:shape:${slideId}:${shapeId}`, dirtyState: 'created' }),
  });
}
