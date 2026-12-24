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
import { pptxLineDash, resolvePptxTable } from '@mokrew/pptx-shared/pptx-table-style';
import { numeric, object } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { paintDrawingBackground } from './slide-background.js';
import { shapePaint } from './slide-shape-geometry.js';

type ResourceUrl = (id: string) => Promise<string>;
const svgNamespace = 'http://www.w3.org/2000/svg';

export function slideTableAppearance(base: Fields, slide: Fields, table: Fields, inheritedFill: Fields,
  pointSize: (point: number) => string, resource: ResourceUrl) {
  const resolved = resolvePptxTable(base, slide, table, inheritedFill);
  const { width, height, tableFill, rtl, chooseFill } = resolved;
  const paintCell = (cell: HTMLElement, row: number, col: number): Fields => {
    const appearance = resolved.cellAppearance(row, col);
    if (appearance.fill.kind) paintDrawingBackground(cell, appearance.fill, appearance, resource);
    return appearance.text;
  };
  const svg = document.createElementNS(svgNamespace, 'svg');
  svg.classList.add('slide-table-borders');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
  svg.setAttribute('preserveAspectRatio', 'none');
  const defs = document.createElementNS(svgNamespace, 'defs');
  const paints = new Map<Fields, string>();
  const segments: (() => void)[] = [];
  const stroke = (position: () => [number, number, number, number], line: Fields | undefined, segment: string) => {
    if (!line || line.kind === 'none') return;
    const thickness = line.width === undefined ? .75 : numeric(line.width);
    if (thickness <= 0) return;
    let color = paints.get(line);
    if (!color) {
      color = shapePaint(defs, chooseFill(line.fill ? object(line.fill) : line), width, height, numeric(table.rotation), resource);
      paints.set(line, color);
    }
    if (color === 'none') return;
    const path = document.createElementNS(svgNamespace, 'line');
    path.dataset.slideTableBorder = segment;
    const place = () => {
      const [x1, y1, x2, y2] = position();
      path.setAttribute('x1', String(x1));
      path.setAttribute('x2', String(x2));
      path.setAttribute('y1', String(y1));
      path.setAttribute('y2', String(y2));
    };
    place();
    segments.push(place);
    path.setAttribute('stroke', color);
    path.setAttribute('vector-effect', 'non-scaling-stroke');
    path.setAttribute('stroke-linecap', line.cap === 'rnd' ? 'round' : line.cap === 'sq' ? 'square' : 'butt');
    path.style.strokeWidth = pointSize(thickness);
    const dash = pptxLineDash(line);
    if (dash) path.style.strokeDasharray = dash.map(value => pointSize(value * thickness)).join(' ');
    svg.append(path);
  };
  resolved.visitEdges(stroke);
  if (defs.childElementCount) svg.prepend(defs);
  return { rtl, paintCell, borders: svg,
    setTracks(widths: number[], heights: number[]) {
      resolved.setTracks(widths, heights);
      for (const place of segments) place();
    },
    paintFrame: (node: HTMLElement) => paintDrawingBackground(node, tableFill, { width, height }, resource) };
}
