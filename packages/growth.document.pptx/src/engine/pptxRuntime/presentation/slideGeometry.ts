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
import { itemAt } from '@mokrew/contracts/field-values';
import { readDrawingShapeGeometry, resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import type { GeometryDefinition } from '@mokrew/document/drawing/shape-geometry-core';

// Only authored guides have named dependencies. A later assignment can
// legitimately reuse the previous value, so resolve names by occurrence.
function cyclicGuide(source: GeometryDefinition) {
  const guides = [...source.adjustments, ...source.guides];
  const first = new Map<string, number>(), previous = new Map<string, number>();
  for (const [i, guide] of guides.entries()) if (!first.has(guide.name)) first.set(guide.name, i);
  const remaining = new Uint32Array(guides.length);
  const consumers = new Map<number, number[]>();
  const ready: number[] = [];
  for (const [i, {name, formula}] of guides.entries()) {
    for (const part of formula.trim().split(/\s+/u).slice(1)) {
      const dependency = previous.get(part) ?? first.get(part);
      if (dependency === undefined || Number.isFinite(Number(part))) continue;
      let edges = consumers.get(dependency);
      if (!edges) consumers.set(dependency, edges = []);
      edges.push(i);
      remaining[i] = itemAt(remaining, i) + 1;
    }
    if (!remaining[i]) ready.push(i);
    previous.set(name, i);
  }
  for (const guide of ready) {
    for (const dependent of consumers.get(guide) ?? []) {
      remaining[dependent] = itemAt(remaining, dependent) - 1;
      if (!remaining[dependent]) ready.push(dependent);
    }
  }
  // Follow unresolved operands to identify a cycle member, even if a
  // downstream path was declared before its dependencies.
  let current = remaining.findIndex(n => n !== 0);
  if (current === -1) return;
  const visited = new Set<number>();
  while (!visited.has(current)) {
    visited.add(current);
    const next = itemAt(guides, current).formula.trim().split(/\s+/u).slice(1)
      .map(part => first.get(part)).find(i => i !== undefined && remaining[i]);
    if (next === undefined) break;
    current = next;
  }
  return itemAt(guides, current).name;
}

function checked(geometry: ReturnType<typeof readDrawingShapeGeometry>, width:number, height:number) {
  if (!geometry || !('source' in geometry) || !geometry.source) return geometry;
  const guide = cyclicGuide(geometry.source);
  if (guide === undefined) return geometry;
  // Preserve the authored path for round trips. Canvas, hit testing and
  // export consume the same fallback without exposing fictitious handles.
  const fallback = resolveDrawingShapeGeometry({kind:'preset',preset:'rect',adjustments:[]},width,height);
  if (!('paths' in fallback)) throw new Error('Missing rectangle geometry');
  return Object.freeze({...geometry, paths:fallback.paths, ...(fallback.textBounds ? { textBounds: fallback.textBounds } : {}),
    handles:[], connections:[], unavailable:Object.freeze({reason:'guide-cycle',guide,appearance:'rect'})});
}

export function readSlideGeometry(...args: Parameters<typeof readDrawingShapeGeometry>) {
  return checked(readDrawingShapeGeometry(...args),args[1],args[2]);
}
export function resolveSlideGeometry(...args: Parameters<typeof resolveDrawingShapeGeometry>) {
  return checked(resolveDrawingShapeGeometry(...args),args[1],args[2]);
}
