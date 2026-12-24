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
import type { OfficeChartSeriesData } from '@mokrew/document/drawing/chart-creation';

export type ChartCell = Readonly<{ sheet: string; cell: string; value: number | string }>;
export type DocxWorkbook = Readonly<{
  path: string;
  seed?: { series: readonly OfficeChartSeriesData[]; strict: boolean };
  changes: readonly ChartCell[];
}>;
