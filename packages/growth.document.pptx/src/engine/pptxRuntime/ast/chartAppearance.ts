export const PPTX_CHART_MARKER_SYMBOLS = [
  'circle', 'dash', 'diamond', 'dot', 'none', 'plus', 'square', 'star', 'triangle', 'x',
] as const;
export const PPTX_CHART_DATA_TABLE_FLAGS = ['horizontal', 'vertical', 'outline', 'keys'] as const;
export const PPTX_DEFAULT_MINOR_GRIDLINES = Object.freeze({ color: '839B9F', dash: 'sysDot', hidden: false });

export type PptxChartMarkerSymbol = (typeof PPTX_CHART_MARKER_SYMBOLS)[number];
export type PptxChartMarker = Readonly<{ symbol: PptxChartMarkerSymbol; size: number }>;
export type PptxChartDataTable = Readonly<Record<(typeof PPTX_CHART_DATA_TABLE_FLAGS)[number], boolean>>;
export type PptxChartMinorGridlines = Readonly<{ color?: string; dash?: string; hidden: boolean }>;
export type PptxChartScale = Readonly<{ min?: number; max?: number; step?: number; logBase?: number; minorStep?: number }>;
export type PptxChartValueAxis = Readonly<{
  id: string; type: string; minimum?: number; maximum?: number; logBase?: number;
}>;
export type PptxChartAppearance = Readonly<{
  plot: 'column' | 'line';
  valueAxisId?: string;
  valueAxisHasScaling?: boolean;
  scale?: PptxChartScale;
  logScaleAllowed: boolean;
  minorGridlines?: PptxChartMinorGridlines;
  series: readonly Readonly<{ index: number; marker?: Readonly<{ symbol?: string; size?: number }> }>[];
  dataTable?: PptxChartDataTable;
}>;

type Target = Readonly<{ slideId: string; shapeId: string }>;
export type PptxChartAppearanceCommand = Target & (
  Readonly<{ kind: 'presentation.setChartMarker'; seriesIndex: number; symbol: PptxChartMarkerSymbol; size: number }> |
  Readonly<{ kind: 'presentation.setChartLogScale'; axisId?: string; base: number | null }> |
  Readonly<{ kind: 'presentation.setChartMinorGridlines'; axisId?: string; visible: boolean }> |
  (Readonly<{ kind: 'presentation.setChartDataTable'; visible: boolean }> & Partial<PptxChartDataTable>)
);
export type PptxChartAppearanceEdit = Target & (
  Readonly<{ kind: 'chartSeriesMarker'; seriesIndex: number; marker: PptxChartMarker }> |
  Readonly<{ kind: 'chartValueScale'; axisId: string; base: number | null }> |
  Readonly<{ kind: 'chartMinorGridlines'; axisId: string; gridlines: PptxChartMinorGridlines | null }> |
  Readonly<{ kind: 'chartDataTable'; flags: Partial<PptxChartDataTable> | null }>
);

export function isPptxChartAppearanceCommand(kind: string): kind is PptxChartAppearanceCommand['kind'] {
  return kind === 'presentation.setChartMarker' || kind === 'presentation.setChartLogScale'
    || kind === 'presentation.setChartMinorGridlines' || kind === 'presentation.setChartDataTable';
}

export function isPptxChartAppearanceEdit(kind: string): kind is PptxChartAppearanceEdit['kind'] {
  return kind === 'chartSeriesMarker' || kind === 'chartValueScale' || kind === 'chartMinorGridlines' || kind === 'chartDataTable';
}

export function canUsePptxLogScale(series: readonly Readonly<{ values: readonly (number | string)[] }>[],
  scale: PptxChartScale | undefined): boolean {
  const positive = (value: number | string) => Number.isFinite(Number(value)) && Number(value) > 0;
  return scale !== undefined && (scale.min === undefined || positive(scale.min))
    && (scale.max === undefined || positive(scale.max))
    && (scale.min === undefined || scale.max === undefined || scale.min < scale.max)
    && series.length > 0 && series.every(item => item.values.length > 0 && item.values.every(positive));
}
