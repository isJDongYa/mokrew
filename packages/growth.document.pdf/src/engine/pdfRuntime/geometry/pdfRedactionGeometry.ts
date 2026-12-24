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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
type Point = [number, number];

export function pdfRedactionPolygons(rect: number[], coordinates: unknown): Point[][] {
  const [left, bottom, right, top] = pdfBoxCoordinates(rect);
  const rectangle: Point[] = [[left, bottom], [right, bottom], [right, top], [left, top]];
  if (!isList(coordinates) || !coordinates.length || coordinates.length % 8 !== 0) return [rectangle];
  if (!coordinates.every((value: unknown):value is number => typeof value==='number' && Number.isFinite(value))) return [rectangle];
  const polygons: Point[][] = [];
  for (let offset = 0; offset < coordinates.length; offset += 8) {
    const points: Point[] = [];
    for (let index = offset; index < offset + 8; index += 2) {
      const x = coordinates[index], y = coordinates[index + 1];
      if (x===undefined || y===undefined || x < left - .001 || x > right + .001 || y < bottom - .001 || y > top + .001) {
        return [rectangle];
      }
      points.push([x, y]);
    }
    const center = points.reduce(([x, y], [px, py]) => [x + px / 4, y + py / 4], [0, 0]);
    const angle = ([x, y]: Point) => Math.atan2(y - center[1], x - center[0]);
    // Both specification-order and Acrobat-order quadrilaterals occur in authored PDFs.
    points.sort((first, second) => angle(first) - angle(second));
    const turns = points.map(([x, y], index) => {
      const [a, b] = itemAt(points, (index + 1) % 4);
      const [c, d] = itemAt(points, (index + 2) % 4);
      return (a - x) * (d - b) - (b - y) * (c - a);
    });
    if (turns.some(turn => turn <= 0)) return [rectangle];
    polygons.push(points);
  }
  return polygons;
}

export function pdfRedactionPath(points: Point[], left: number, bottom: number): string {
  const coordinate = (value: number) => value.toFixed(6).replace(/\.?0+$/u, '');
  return points.map(([x, y], index) =>
    coordinate(x - left) + ' ' + coordinate(y - bottom) + (index ? ' l' : ' m')).join('\n') + '\nh';
}
