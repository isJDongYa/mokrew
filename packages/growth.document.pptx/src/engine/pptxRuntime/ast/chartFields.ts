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
export type ChartField = Readonly<{
  id: string; version: string; name: string; host: string; seriesIndex?: number; axisId?: string;
  pointId?: string; pointIndex?: number; parentId?: string; value?: string; reference?: string;
  pivot?:Readonly<{status:'resolved'|'unresolved';part?:string;cachePart?:string;cacheId?:string;rowCount?:number;columnCount?:number}>;
  flags?: Readonly<Record<string,boolean>>; levels?: readonly (readonly {index:number;value:string}[])[];
}>;
