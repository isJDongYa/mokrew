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

export type PptxChartMarkerSymbol = (typeof PPTX_CHART_MARKER_SYMBOLS)[number];
export type PptxChartMarker = Readonly<{ symbol: PptxChartMarkerSymbol; size: number }>;
export type PptxChartDataTable = Readonly<Record<(typeof PPTX_CHART_DATA_TABLE_FLAGS)[number], boolean>>;
export type PptxChartMinorGridlines = Readonly<{ color?: string; dash?: string; hidden: boolean }>;
export type PptxChartScale = Readonly<{ min?: number; max?: number; step?: number; logBase?: number; minorStep?: number }>;
export type PptxChartValueAxis = Readonly<{
  id: string; type: string; minimum?: number; maximum?: number; logBase?: number; majorUnit?: number; minorUnit?: number;
}>;
export type PptxAxisBounds = Readonly<Partial<Record<'minimum'|'maximum'|'majorUnit'|'minorUnit',number|null>>>;
export type PptxChartAxisRole = 'category' | 'value';
export type PptxChartType = 'bar' | 'line';
type LegendPosition = (typeof PPTX_CHART_LEGEND_POSITIONS)[number];
type ChartLabels = Readonly<Partial<Record<(typeof PPTX_CHART_LABEL_FLAGS)[number], boolean>> & {
  separator?: string; position?: string; hidden?: boolean;
}>;
type ChartPointLabel = ChartLabels & Readonly<{ index: number; text?: string; textEditable?: boolean; layout?: ChartLayout }>;
type ChartThemePaint = Readonly<{ color?: string; scheme: string; transparency?: number;
  schemeTransforms?: readonly { type: string; amount: number }[] }>;
type ChartSeriesStyle = Readonly<{
  fillPaint?: ChartThemePaint; pointPaints?: Readonly<Record<number,ChartThemePaint>>;
  fillColor?: string; pointColors?: Readonly<Record<number, string>>;
  index: number; marker?: Readonly<{ symbol?: string; size?: number }>;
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
export type PptxChartAppearance = Readonly<{
  plot: 'column' | 'line';
  layout?: ChartLayout;
  titlePresent?: boolean;
  titleEditable?: boolean;
  titleLayout?: ChartLayout;
  style?: number;
  canSetStyle?: boolean;
  canAddSeries?: boolean;
  canFilterSeries?: boolean;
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
}>;

type Target = Readonly<{ slideId: string; shapeId: string }>;
export type PptxChartAppearanceCommand = Target & (
  Readonly<{ kind: 'presentation.setChartType'; chartType: PptxChartType }> |
  Readonly<{ kind: 'presentation.setChartLayout'; mode: 'automatic' | 'compact' }> |
  Readonly<{ kind: 'presentation.setChartElementFill'; seriesIndex: number; pointIndex?: number; color: string | null }> |
  Readonly<{ kind: 'presentation.setChartStyle'; style: number }> |
  Readonly<{ kind: 'presentation.setChartTitle'; text: string }> |
  Readonly<{ kind: 'presentation.setChartElementPosition'; element: ChartLayoutElement; position: ChartElementPosition }> |
  Readonly<{ kind: 'presentation.setChartSeriesFilter'; hiddenSeries: readonly number[] }> |
  Readonly<{ kind: 'presentation.setChartAxisTitle'; axis: PptxChartAxisRole; axisId?: string; text: string }> |
  Readonly<{ kind: 'presentation.setChartLegend'; position: LegendPosition | null }> |
  (Readonly<{ kind: 'presentation.setChartDataLabels'; seriesIndex?: number }> & LabelSettings) |
  Readonly<{ kind: 'presentation.setChartPointLabel'; seriesIndex: number; pointIndex: number; text: string }> |
  Readonly<{ kind: 'presentation.setChartMarker'; seriesIndex: number; symbol: PptxChartMarkerSymbol; size: number }> |
  Readonly<{ kind: 'presentation.setChartLogScale'; axisId?: string; base: number | null; bounds?: PptxAxisBounds }> |
  Readonly<{ kind: 'presentation.setChartMinorGridlines'; axisId?: string; visible: boolean }> |
  (Readonly<{ kind: 'presentation.setChartDataTable'; visible: boolean }> & Partial<PptxChartDataTable>)
);
export type PptxChartAppearanceEdit = Target & (
  Readonly<{ kind: 'chartPlotType'; chartType: PptxChartType }> |
  Readonly<{ kind: 'chartLayout'; layout: typeof PPTX_COMPACT_CHART_LAYOUT | null }> |
  Readonly<{ kind: 'chartElementFill'; seriesIndex: number; pointIndex?: number; color: string | null }> |
  Readonly<{ kind: 'chartStyle'; style: number }> |
  Readonly<{ kind: 'chartTitle'; text: string }> |
  Readonly<{ kind: 'chartElementPosition'; element: ChartLayoutElement; position: ChartElementPosition }> |
  Readonly<{ kind: 'chartSeriesFilter'; hiddenSeries: readonly number[] }> |
  Readonly<{ kind: 'chartAxisTitle'; axis: PptxChartAxisRole; axisId: string; text: string | null }> |
  Readonly<{ kind: 'chartLegend'; position: LegendPosition | null }> |
  Readonly<{ kind: 'chartLabels'; seriesIndex?: number; labels: LabelSettings }> |
  Readonly<{ kind: 'chartPointLabel'; seriesIndex: number; pointIndex: number; text: string; position: 'outEnd' | 't' }> |
  Readonly<{ kind: 'chartSeriesMarker'; seriesIndex: number; marker: PptxChartMarker }> |
  Readonly<{ kind: 'chartValueScale'; axisId: string; base: number | null; bounds?: PptxAxisBounds }> |
  Readonly<{ kind: 'chartMinorGridlines'; axisId: string; gridlines: PptxChartMinorGridlines | null }> |
  Readonly<{ kind: 'chartDataTable'; flags: Partial<PptxChartDataTable> | null }>
);
type LabelSettings = Readonly<{ position: string; showValue: boolean; showSeries: boolean; showCategory: boolean; separator: string }>;

const commandKinds = new Set<string>([
  'presentation.setChartMarker', 'presentation.setChartLogScale', 'presentation.setChartMinorGridlines', 'presentation.setChartDataTable',
  'presentation.setChartType', 'presentation.setChartLayout', 'presentation.setChartElementFill', 'presentation.setChartStyle', 'presentation.setChartAxisTitle',
  'presentation.setChartLegend', 'presentation.setChartDataLabels', 'presentation.setChartPointLabel',
  'presentation.setChartTitle', 'presentation.setChartElementPosition', 'presentation.setChartSeriesFilter',
]);
const editKinds = new Set<string>([
  'chartSeriesMarker', 'chartValueScale', 'chartMinorGridlines', 'chartDataTable',
  'chartPlotType', 'chartLayout', 'chartElementFill', 'chartStyle', 'chartAxisTitle', 'chartLegend', 'chartLabels', 'chartPointLabel',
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
    && series.length > 0 && series.every(item => item.values.length > 0 && item.values.every(positive));
}
