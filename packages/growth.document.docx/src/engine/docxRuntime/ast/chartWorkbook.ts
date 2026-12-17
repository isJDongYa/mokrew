import type { OfficeChartSeriesData } from '@mokrew/document/drawing/chart-creation';

export type ChartCell = Readonly<{ sheet: string; cell: string; value: number | string }>;
export type DocxWorkbook = Readonly<{
  path: string;
  seed?: { series: readonly OfficeChartSeriesData[]; strict: boolean };
  changes: readonly ChartCell[];
}>;
