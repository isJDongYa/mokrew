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
export type ChartHit = {
  kind:'title'|'plot'|'axis'|'legend'|'point';
  box:readonly [left:number,top:number,width:number,height:number];
  label?:string;
  seriesIndex?:number;
  pointIndex?:number;
  contains?:(x:number,y:number)=>boolean;
};
export type ChartHitList = ChartHit[];
export const chartCanvasWidth = 640;
export const chartCanvasHeight = 320;

export function chartPoint(hits:ChartHitList|undefined,seriesIndex:number,pointIndex:number,label:string|undefined,
  x:number,y:number,width:number,height:number): void {
  if (!hits) return;
  const min = 7;
  const left = x-(Math.max(width,min)-width)/2,top = y-(Math.max(height,min)-height)/2;
  hits.push({kind:'point',box:[left,top,Math.max(width,min),Math.max(height,min)],seriesIndex,pointIndex,...(label !== undefined && { label })});
}
