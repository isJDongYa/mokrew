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
import { stringValue, type Fields } from '@mokrew/contracts/field-values';

const namespace = 'http://www.w3.org/2000/svg';
const outlineWidths = { sm: 2, med: 3, lg: 5 };
const endPaths: Record<string,string> = {
  triangle: 'M 0 0 L 1 .5 0 1 Z',
  stealth: 'M 0 0 L 1 .5 0 1 .22 .5 Z',
  diamond: 'M 0 .5 L .5 0 1 .5 .5 1 Z',
  oval: 'M 0 .5 A .5 .5 0 0 1 1 .5 A .5 .5 0 0 1 0 .5 Z',
  arrow: 'M 0 0 L 1 .5 0 1',
};
let nextMarker = 0;

export function svg<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number> = {}) {
  const node = document.createElementNS(namespace, tag);
  for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, String(value));
  return node;
}

export function lineMarker(defs: SVGDefsElement, end: Fields, stroke: string) {
  const type = stringValue(end.type);
  const d = endPaths[type];
  if (!d || stroke === 'none') return;
  const dimension = (value: unknown) => outlineWidths[stringValue(value) as keyof typeof outlineWidths] ?? 3;
  const id = 'office-line-end-' + ++nextMarker;
  const marker = svg('marker', { id, markerWidth: dimension(end.length), markerHeight: dimension(end.width),
    viewBox: '0 0 1 1', refX: 1, refY: .5, orient: 'auto-start-reverse' });
  marker.style.overflow = 'visible';
  marker.append(svg('path', { d, fill: type === 'arrow' ? 'none' : stroke,
    ...(type === 'arrow' ? { stroke, 'stroke-width': .14, 'stroke-linejoin': 'round' } : {}) }));
  defs.append(marker);
  return 'url(#' + id + ')';
}
