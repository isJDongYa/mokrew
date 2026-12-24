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
// DrawingML ST_Style in both Strict and Transitional chart schemas.
export function validChartStyle(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value >= 1 && value <= 48;
}
export const PPTX_CHART_MARKER_SYMBOLS = [
  'circle', 'dash', 'diamond', 'dot', 'none', 'plus', 'square', 'star', 'triangle', 'x',
] as const;
export const PPTX_CHART_DATA_TABLE_FLAGS = ['horizontal', 'vertical', 'outline', 'keys'] as const;
export const PPTX_DEFAULT_MINOR_GRIDLINES = Object.freeze({ color: '839B9F', dash: 'sysDot', hidden: false });
export const PPTX_COMPACT_CHART_LAYOUT = Object.freeze({
  target: 'inner', xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor', x: .20, y: .25, width: .65, height: .48,
});
export const PPTX_CHART_LEGEND_POSITIONS = ['b', 't', 'l', 'r', 'tr'] as const;
export const PPTX_CHART_LABEL_FLAGS = ['showValue', 'showCategory', 'showSeries', 'showLegend', 'showPercent', 'showBubble'] as const;

// Other single-plot chart types can retain hidden series without gaining
// unrelated editing capabilities reserved for column and line charts.
type FilterIssue = 'invalid-filter-member' | 'duplicate-filter-binding';
export type PptxChartSeriesFilter = Readonly<{canFilterSeries: boolean; hiddenSeries?: readonly number[]; filterIssue?: FilterIssue}>;
export function newPptxChartSeriesFilter(chartType: string, count: number, strict: boolean, horizontal = false) {
  if (!strict && count > 1 && (horizontal && chartType === 'bar' ||
    ['area', 'area-3d', 'line-3d', 'bar-3d', 'scatter', 'radar', 'surface', 'surface-3d', 'bubble',
      'pie', 'pie-3d', 'doughnut', 'of-pie'].includes(chartType))) {
    return { seriesFilter: Object.freeze({ canFilterSeries: true }) };
  }
  return {};
}

export type PptxChartMarkerSymbol = (typeof PPTX_CHART_MARKER_SYMBOLS)[number];
export type PptxChartMarker = Readonly<{ symbol: PptxChartMarkerSymbol; size: number }>;
export type PptxChartDataTable = Readonly<Record<(typeof PPTX_CHART_DATA_TABLE_FLAGS)[number], boolean>>;
export type PptxChartMinorGridlines = Readonly<{ color?: string; dash?: string; hidden: boolean }>;
export type PptxChartScale = Readonly<{ min?: number; max?: number; step?: number; logBase?: number; minorStep?: number }>;
export type PptxChartValueAxis = Readonly<{
  id: string; type: string; title?: string; titleEditable?: boolean; crossAxisId?: string; minimum?: number; maximum?: number; logBase?: number; majorUnit?: number; minorUnit?: number;
}>;
export type PptxAxisBounds = Readonly<Partial<Record<'minimum'|'maximum'|'majorUnit'|'minorUnit',number|null>>>;
export type PptxChartAxisRole = 'category' | 'value';
export type { PptxChartType } from '@mokrew/pptx-shared/pptx-chart-types';
import type { PptxChartType } from '@mokrew/pptx-shared/pptx-chart-types';
type LegendPosition = (typeof PPTX_CHART_LEGEND_POSITIONS)[number];
type ChartLabels = Readonly<Partial<Record<(typeof PPTX_CHART_LABEL_FLAGS)[number], boolean>> & {
  separator?: string; position?: string; hidden?: boolean;
}>;
type ChartPointLabel = ChartLabels & Readonly<{ index?: number; text?: string; textEditable?: boolean; layout?: ChartLayout;
  numberFormat?: Readonly<{ code?: string; sourceLinked?: boolean }> }>;
type ChartThemePaint = Readonly<{ color?: string; scheme?: string; transparency?: number;
  schemeTransforms?: readonly { type: string; amount: number }[] }>;
export type ChartTrend = Readonly<{ type:'linear'|'exp'|'movingAvg'; forward:number; period:number; equation:boolean }>;
export type ChartErrors = Readonly<{ type:'stdErr'|'stdDev'|'percentage'|'fixedVal'; value:number; direction:'both'|'plus'|'minus' }>;
export type ChartAdornment =
  | Readonly<{ element:'axis'; axis:PptxChartAxisRole; visible:boolean }>
  | Readonly<{ element:'grid'; grid:'majorHorizontal'|'majorVertical'|'minorVertical'; visible:boolean }>
  | Readonly<{ element:'lines'; lines:'dropLines'|'hiLowLines'|null }>
  | Readonly<{ element:'bars'; gap:number|null }>
  | Readonly<{ element:'trend'; seriesIndex:number; trend:ChartTrend|null }>
  | Readonly<{ element:'errors'; seriesIndex:number; errors:ChartErrors|null }>;
type ChartSeriesStyle = Readonly<{
  trend?: ChartTrend; errors?: ChartErrors;
  complexTrend?: boolean; complexErrors?: boolean;
  negativePaint?:Readonly<{color:string;scheme?:string;transparency?:number}>;
  fillPaint?: ChartThemePaint; pointPaints?: Readonly<Record<number,ChartThemePaint>>;
  fillColor?: string; pointColors?: Readonly<Record<number, string>>;
  index: number; smooth?: boolean; marker?: Readonly<{ symbol?: string; size?: number }>;
  pointMarkers?: Readonly<Record<number, Readonly<{ symbol?: string; size?: number }>>>;
  labels?: ChartLabels; indices: readonly number[]; points: readonly ChartPointLabel[];
}>;
type ChartLayout = Readonly<{
  target?: string; xMode?: string; yMode?: string; wMode?: string; hMode?: string;
  x?: number; y?: number; width?: number; height?: number;
}>;
export type ChartLayoutElement = Readonly<{ kind: 'title' | 'legend' }>
  | Readonly<{ kind: 'axis-title'; axis: PptxChartAxisRole }>
  | Readonly<{ kind: 'label'; seriesIndex: number; pointIndex: number }>;
type ChartElementPosition = Readonly<{ x: number; y: number }>;
export type PptxAlternateChartStyle = Readonly<{
  source: 'office-2010' | 'fallback' | 'unresolved';
  primary?: number;
  fallback?: number;
  issue?: 'ambiguous-structure' | 'invalid-extension' | 'unsupported-choice' | 'invalid-fallback' | 'fallback-disagrees';
}>;
export type PptxChartAppearance = Readonly<{
  plot: 'column' | 'line';
  smooth?: boolean;
  layout?: ChartLayout;
  titlePresent?: boolean;
  titleOverlay?: boolean;
  areaPaint?: ChartThemePaint;
  plotPaint?: ChartThemePaint;
  areaColor?: string;
  plotColor?: string;
  hideCategory?: boolean;
  hideValue?: boolean;
  majorHorizontal?: boolean;
  majorVertical?: boolean;
  minorVertical?: boolean;
  dropLines?: boolean;
  hiLowLines?: boolean;
  barGap?: number;
  titleEditable?: boolean;
  titleLayout?: ChartLayout;
  style?: number;
  alternateStyle?: PptxAlternateChartStyle;
  titleTextPoints?: number;
  canSetStyle?: boolean;
  canAddSeries?: boolean;
  canFilterSeries?: boolean;
  filterIssue?: FilterIssue;
  hiddenSeries?: readonly number[];
  axisTitles?: Readonly<Partial<Record<PptxChartAxisRole, string>>>;
  axisTitleTargets?: Readonly<Partial<Record<PptxChartAxisRole, Readonly<{ id: string; textEditable: boolean }>>>>;
  axisTitleLayouts?: Readonly<Partial<Record<PptxChartAxisRole, ChartLayout>>>;
  legend?: Readonly<{ position: string; overlay: boolean; layout?: ChartLayout }>;
  labels?: ChartLabels;
  valueAxisId?: string;
  valueAxisHasScaling?: boolean;
  scale?: PptxChartScale;
  logScaleAllowed: boolean;
  minorGridlines?: PptxChartMinorGridlines;
  series: readonly ChartSeriesStyle[];
  dataTable?: PptxChartDataTable;
  hiddenDataTable?: PptxChartDataTable;
}>;

type Target = Readonly<{ slideId: string; shapeId: string }>;
export type PptxChartAppearanceCommand = Target & (
  Readonly<{ kind: 'presentation.setChartType'; chartType: PptxChartType }> |
  Readonly<{ kind: 'presentation.setChartLayout'; mode: 'automatic' | 'compact' }> |
  Readonly<{ kind: 'presentation.setChartLayout'; mode: 'element'; setting: ChartAdornment }> |
  Readonly<{ kind: 'presentation.setChartElementFill'; area:'plot'|'area'; color?:string|null; scheme?:string }> |
  Readonly<{ kind: 'presentation.setChartElementFill'; seriesIndex: number; pointIndex?: number; color?: string | null; scheme?: string }> |
  Readonly<{ kind: 'presentation.repairChartAxisIds' }> |
  Readonly<{ kind: 'presentation.setChartStyle'; style: number }> |
  Readonly<{ kind: 'presentation.setChartTitle'; text: string; overlay?: boolean; replaceTitle?: boolean }> |
  Readonly<{ kind: 'presentation.setChartElementPosition'; element: ChartLayoutElement; position: ChartElementPosition | null }> |
  Readonly<{ kind: 'presentation.setChartSeriesFilter'; hiddenSeries: readonly number[] }> |
  Readonly<{ kind: 'presentation.setChartAxisTitle'; axis: PptxChartAxisRole; axisId?: string; text: string }> |
  Readonly<{ kind: 'presentation.setChartLegend'; position: LegendPosition | null }> |
  (Readonly<{ kind: 'presentation.setChartDataLabels'; seriesIndex?: number }> & LabelSettings) |
  Readonly<{ kind: 'presentation.setChartPointLabel'; seriesIndex: number; pointIndex: number; text?: string; numberFormat?: string }> |
  Readonly<{ kind: 'presentation.setChartMarker'; seriesIndex: number; pointIndex?: number; symbol: PptxChartMarkerSymbol; size: number }> |
  Readonly<{ kind: 'presentation.setChartLogScale'; axisId?: string; base: number | null; bounds?: PptxAxisBounds }> |
  Readonly<{ kind: 'presentation.setChartMinorGridlines'; axisId?: string; visible: boolean }> |
  (Readonly<{ kind: 'presentation.setChartDataTable'; visible: boolean }> & Partial<PptxChartDataTable>)
);
export type PptxChartAppearanceEdit = Target & (
  Readonly<{ kind: 'chartPlotType'; chartType: PptxChartType }> |
  Readonly<{ kind: 'chartAdornment'; setting: ChartAdornment }> |
  Readonly<{ kind: 'chartLayout'; layout: typeof PPTX_COMPACT_CHART_LAYOUT | null }> |
  Readonly<{ kind: 'chartElementFill'; area:'plot'|'area'; color?:string|null; scheme?:string }> |
  Readonly<{ kind: 'chartElementFill'; seriesIndex: number; pointIndex?: number; color?: string | null; scheme?: string }> |
  Readonly<{ kind: 'chartAxisIdRepair'; mapping: readonly Readonly<{ from: string; to: string }>[] }> |
  Readonly<{ kind: 'chartStyle'; style: number; primary?: number }> |
  Readonly<{ kind: 'chartTitle'; text: string; overlay?: boolean; replaceTitle?: boolean }> |
  Readonly<{ kind: 'chartElementPosition'; element: ChartLayoutElement; position: ChartElementPosition | null }> |
  Readonly<{ kind: 'chartSeriesFilter'; hiddenSeries: readonly number[] }> |
  Readonly<{ kind: 'chartAxisTitle'; axis: PptxChartAxisRole; axisId: string; text: string | null }> |
  Readonly<{ kind: 'chartLegend'; position: LegendPosition | null }> |
  Readonly<{ kind: 'chartLabels'; plot: boolean; series: readonly number[]; labels: LabelSettings;
    defaults: Required<Pick<ChartLabels, 'showLegend' | 'showPercent' | 'showBubble'>> }> |
  Readonly<{ kind: 'chartPointNumberFormat'; seriesIndex: number; pointIndex: number; format: string }> |
  Readonly<{ kind: 'chartPointLabel'; disableRange?:boolean; overrideDefault?:boolean; seriesIndex: number; pointIndex: number; text: string; position: 'outEnd' | 't' }> |
  Readonly<{ kind: 'chartSeriesMarker'; seriesIndex: number; pointIndex?: number; marker: PptxChartMarker }> |
  Readonly<{ kind: 'chartValueScale'; axisId: string; base: number | null; bounds?: PptxAxisBounds }> |
  Readonly<{ kind: 'chartMinorGridlines'; axisId: string; gridlines: PptxChartMinorGridlines | null }> |
  Readonly<{ kind: 'chartDataTable'; flags: Partial<PptxChartDataTable> | null }>
);
type LabelSettings = Readonly<{ position: string; showValue: boolean; showSeries: boolean; showCategory: boolean; separator: string }>;

const commandKinds = new Set<string>([
  'presentation.setChartMarker', 'presentation.setChartLogScale', 'presentation.setChartMinorGridlines', 'presentation.setChartDataTable',
  'presentation.setChartType', 'presentation.setChartLayout', 'presentation.setChartElementFill', 'presentation.setChartStyle', 'presentation.repairChartAxisIds', 'presentation.setChartAxisTitle',
  'presentation.setChartLegend', 'presentation.setChartDataLabels', 'presentation.setChartPointLabel',
  'presentation.setChartTitle', 'presentation.setChartElementPosition', 'presentation.setChartSeriesFilter',
]);
const editKinds = new Set<string>([
  'chartSeriesMarker', 'chartValueScale', 'chartMinorGridlines', 'chartDataTable',
  'chartPlotType', 'chartLayout', 'chartAdornment', 'chartElementFill', 'chartStyle', 'chartAxisIdRepair', 'chartAxisTitle', 'chartLegend', 'chartLabels', 'chartPointLabel', 'chartPointNumberFormat',
  'chartTitle', 'chartElementPosition', 'chartSeriesFilter',
]);

export function isPptxChartAppearanceCommand(kind: string): kind is PptxChartAppearanceCommand['kind'] {
  return commandKinds.has(kind);
}

export function isPptxChartAppearanceEdit(kind: string): kind is PptxChartAppearanceEdit['kind'] {
  return editKinds.has(kind);
}

export function canUsePptxLogScale(series: readonly Readonly<{ values: readonly (number | string)[] }>[],
  scale: PptxChartScale | undefined): boolean {
  const positive = (value: number | string) => Number.isFinite(Number(value)) && Number(value) > 0;
  return scale !== undefined && (scale.min === undefined || positive(scale.min))
    && (scale.max === undefined || positive(scale.max))
    && (scale.min === undefined || scale.max === undefined || scale.min < scale.max)
    && series.length > 0 && series.every(item => item.values.some(positive)
      && item.values.every(value => value === '' || positive(value)));
}
