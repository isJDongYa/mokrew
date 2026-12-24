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
// Common drawing surface for browser canvases and the native page renderer.
export type ChartCanvas = Pick<CanvasRenderingContext2D,
  'arc' | 'beginPath' | 'clip' | 'closePath' | 'createLinearGradient' | 'fill' | 'fillRect' | 'fillStyle' |
  'fillText' | 'font' | 'globalAlpha' | 'lineTo' | 'lineWidth' | 'moveTo' | 'rect' | 'restore' | 'rotate' |
  'save' | 'setLineDash' | 'stroke' | 'strokeRect' | 'strokeStyle' | 'textAlign' | 'textBaseline' | 'translate'> & {
    measureText(text:string): Pick<TextMetrics,'width'|'actualBoundingBoxAscent'|'actualBoundingBoxDescent'>;
  };

import { itemAt, object } from '@mokrew/contracts/field-values';

export const chartSize = { width: 640, height: 320 } as const;
export type ChartBox = { x: number; y: number; width: number; height: number };
export type ChartPoint = { x: number; y: number };
export type ChartElement = {
  kind: 'area' | 'plot' | 'title' | 'legend' | 'axis' | 'axis-title' | 'series' | 'point' | 'label';
  axis?: 'category' | 'value' | 'secondary';
  seriesIndex?: number;
  pointIndex?: number;
};
type ChartShape = { from: ChartPoint; to: ChartPoint }
  | { center: ChartPoint; radius: number; innerRadius?: number; start: number; end: number };
export type ChartRegion = {
  target: ChartElement; box: ChartBox; label?: string; movable?: boolean; shape?: ChartShape;
};
export type ChartScene = ChartRegion[];

export function chartElementKey(target?: ChartElement): string {
  return target ? [target.kind, target.axis, target.seriesIndex, target.pointIndex].join(':') : '';
}

export function chartBoxUnion(boxes: readonly ChartBox[]): ChartBox | undefined {
  if (!boxes.length) return;
  const x = Math.min(...boxes.map(box => box.x)), y = Math.min(...boxes.map(box => box.y));
  return { x, y, width: Math.max(...boxes.map(box => box.x + box.width)) - x,
    height: Math.max(...boxes.map(box => box.y + box.height)) - y };
}

export function chartBoxIntersection(box: ChartBox, clip: ChartBox): ChartBox | undefined {
  const x = Math.max(box.x, clip.x), y = Math.max(box.y, clip.y);
  const width = Math.min(box.x + box.width, clip.x + clip.width) - x;
  const height = Math.min(box.y + box.height, clip.y + clip.height) - y;
  return width > 0 && height >= 0 ? { x, y, width, height } : undefined;
}

export function chartTextBox(context: ChartCanvas, value: string, x: number, y: number,
  max: number, lines = 1, lineHeight = 12): ChartBox {
  const metrics = context.measureText(value);
  const width = Math.max(2, Math.min(max, metrics.width));
  const actualHeight = metrics.actualBoundingBoxAscent + metrics.actualBoundingBoxDescent;
  const height = Math.max(12, actualHeight + 2);
  const align = context.textAlign;
  return { x: x - width * (align === 'center' ? .5 : align === 'right' || align === 'end' ? 1 : 0),
    y: y - Math.max(10, metrics.actualBoundingBoxAscent + 1) - (lines - 1) * lineHeight,
    width, height: height + (lines - 1) * lineHeight };
}

export function chartManualPosition(box: ChartBox, value: unknown): ChartPoint {
  const layout = object(value);
  const x = typeof layout.x === 'number' ? layout.x * chartSize.width + (layout.xMode === 'edge' ? 0 : box.x) : box.x;
  const y = typeof layout.y === 'number' ? layout.y * chartSize.height + (layout.yMode === 'edge' ? 0 : box.y) : box.y;
  return { x, y };
}

export function chartTextAtLayout(context: ChartCanvas, text: string, x: number, baseline: number,
  max: number, layout: unknown, measure: boolean): ChartBox | undefined {
  const natural = layout || measure ? chartTextBox(context, text, x, baseline, max) : undefined;
  const point = natural && chartManualPosition(natural, layout);
  context.fillText(text, x + (point ? point.x - natural.x : 0), baseline + (point ? point.y - natural.y : 0), max);
  return natural && point && { ...natural, ...point };
}

export function addChartSeriesRegion(scene: ChartScene, index: number, label: string, boxes: ChartBox[]): void {
  const box = chartBoxUnion(boxes);
  if (box) scene.push({ target: { kind: 'series', seriesIndex: index }, box, label });
}

export function chartHit(scene: ChartScene, point: ChartPoint, tolerance: ChartPoint): ChartRegion | undefined {
  const contains = (box: ChartBox, cancelMargin = false) => {
    const px = cancelMargin ? 0 : tolerance.x, py = cancelMargin ? 0 : tolerance.y;
    return point.x >= box.x - px && point.x <= box.x + box.width + px
      && point.y >= box.y - py && point.y <= box.y + box.height + py;
  };
  for (let at = scene.length - 1; at >= 0; at--) {
    const region = itemAt(scene, at);
    const { target, shape, box } = region;
    if (shape) {
      if ('from' in shape) {
        const dx = (shape.to.x - shape.from.x) / tolerance.x, dy = (shape.to.y - shape.from.y) / tolerance.y;
        const x = (point.x - shape.from.x) / tolerance.x, y = (point.y - shape.from.y) / tolerance.y;
        const length = dx * dx + dy * dy;
        if (!length) continue;
        const along = Math.max(0, Math.min(1, (dx * x + dy * y) / length));
        if (Math.hypot(x - along * dx, y - along * dy) <= 1) return region;
      } else {
        const { center, start, end, radius } = shape;
        const dx = point.x - center.x, dy = point.y - center.y;
        let angle = Math.atan2(dy, dx);
        angle += Math.ceil((start - angle) / (2 * Math.PI)) * 2 * Math.PI;
        const distance = Math.hypot(dx, dy);
        if (distance >= (shape.innerRadius ?? 0) && distance <= radius && angle >= start && angle <= end) return region;
      }
    } else if (target.kind !== 'series' && contains(box, target.kind === 'area' || target.kind === 'plot')) return region;
  }
  return undefined;
}

export function chartRegion(scene: ChartScene, target: ChartElement): ChartRegion | undefined {
  const key = chartElementKey(target);
  return scene.find(region => !region.shape && chartElementKey(region.target) === key)
    ?? scene.find(region => chartElementKey(region.target) === key);
}
