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
import { optionalField } from '@mokrew/contracts/field-values';
export type MoveAxis = 'x' | 'y';
type Span = [number, number];
type Anchors = [number, number, number];
export type MoveEdges = Record<MoveAxis, Anchors>;
type Source = 'reference' | 'page-center' | 'page-edge' | 'object' | 'spacing' | 'grid';
type Target = { at: number; source: Source; peer?: MoveEdges };
type Snap = { value: number; source?: Source; at?: number; peer?: MoveEdges;
  gaps?: [Span, Span]; neighbors?: [MoveEdges, MoveEdges] };

const enterDistance = 5;
const exitDistance = 8;
const priority: Record<Source, number> = { reference: 0, 'page-center': 1, 'page-edge': 1, object: 1, spacing: 2, grid: 3 };
export const perpendicular = (axis: MoveAxis): MoveAxis => axis === 'x' ? 'y' : 'x';

function extent(edges: Anchors, offset = 0): Span {
  return [edges[0] + offset, edges[2] + offset];
}

export function spacingBand(axis: MoveAxis, moving: MoveEdges, offset: number, neighbors: readonly MoveEdges[]): Span {
  const cross = perpendicular(axis);
  const band = extent(moving[cross], offset);
  for (const peer of neighbors) {
    band[0] = Math.max(band[0], peer[cross][0]);
    band[1] = Math.min(band[1], peer[cross][2]);
  }
  return band;
}

function nearestAlignment(delta: number, sets: readonly Anchors[], targets: readonly Target[], radius: number,
  visible: ReadonlySet<MoveEdges>): Snap | undefined {
  for (const anchors of sets) {
    let best: Snap | undefined;
    let distance = radius;
    for (const target of targets) {
      if (target.peer && !visible.has(target.peer)) continue;
      for (const anchor of anchors) {
        const value = target.at - anchor;
        const error = Math.abs(delta - value);
        if (error > distance || error === distance && best) continue;
        distance = error;
        best = { value, source: target.source, at: target.at, ...optionalField('peer', target.peer) };
      }
    }
    if (best) return best;
  }
  return undefined;
}

function spacingSnap(axis: MoveAxis, delta: number, crossDelta: number, moving: MoveEdges,
  visible: ReadonlySet<MoveEdges>, radius: number): Snap | undefined {
  const [lead, end] = extent(moving[axis], delta);
  const width = end - lead;
  const peers = [...visible].filter(peer => {
    const band = spacingBand(axis, moving, crossDelta, [peer]);
    return band[1] > band[0];
  });
  const preceding = (limit: number) => peers.reduce<MoveEdges | undefined>((nearest, peer) =>
    peer[axis][2] <= limit && (!nearest || peer[axis][2] > nearest[axis][2]) ? peer : nearest, undefined);
  const following = (limit: number) => peers.reduce<MoveEdges | undefined>((nearest, peer) =>
    peer[axis][0] >= limit && (!nearest || peer[axis][0] < nearest[axis][0]) ? peer : nearest, undefined);
  const before = preceding(lead);
  const after = following(end);
  let best: Snap | undefined;
  let distance = radius;
  function offer(at: number, gaps: [Span, Span], neighbors: [MoveEdges, MoveEdges]): void {
    const error = Math.abs(lead - at);
    const band = spacingBand(axis, moving, crossDelta, neighbors);
    if (error > distance || error === distance && best || band[1] <= band[0]) return;
    if (gaps.some(([a, b]) => b - a <= 0)) return;
    if (peers.some(peer => !neighbors.includes(peer) && peer[axis][0] < at + width && peer[axis][2] > at)) return;
    distance = error;
    best = { value: at - moving[axis][0], source: 'spacing', gaps, neighbors };
  }
  if (before && after) {
    const left = before[axis][2], right = after[axis][0];
    const at = (left + right - width) / 2;
    offer(at, [[left, at], [at + width, right]], [before, after]);
  }
  const first = before && preceding(before[axis][0]);
  if (first && before) {
    const fixed: Span = [first[axis][2], before[axis][0]];
    const at = before[axis][2] + fixed[1] - fixed[0];
    offer(at, [fixed, [before[axis][2], at]], [first, before]);
  }
  const last = after && following(after[axis][2]);
  if (last && after) {
    const fixed: Span = [after[axis][2], last[axis][0]];
    const right = after[axis][0] - (fixed[1] - fixed[0]);
    offer(right - width, [[right, after[axis][0]], fixed], [after, last]);
  }
  return best;
}

export function slideMoveSnapping({ moving, primary, peers, size, scale, references, smart, grid }: {
  moving: MoveEdges; primary?: MoveEdges; peers: readonly MoveEdges[];
  size: Record<MoveAxis, number>; scale: Record<MoveAxis, number>;
  references: Record<MoveAxis, number[]>; smart: boolean; grid?: Record<MoveAxis, number>;
}) {
  const targets = (axis: MoveAxis): Target[] => [
    { at: size[axis] / 2, source: 'page-center' },
    { at: 0, source: 'page-edge' },
    { at: size[axis], source: 'page-edge' },
    ...peers.flatMap(peer => peer[axis].map<Target>(at => ({ at, source: 'object', peer }))),
  ];
  const smartTargets = { x: targets('x'), y: targets('y') };
  const guides = (axis: MoveAxis) => references[axis].map<Target>(at => ({ at, source: 'reference' }));
  const referenceTargets = { x: guides('x'), y: guides('y') };
  const active: Partial<Record<MoveAxis, Snap>> = {};
  function snap(axis: MoveAxis, delta: number, cross: number, enabled: boolean, visible: ReadonlySet<MoveEdges>): Snap {
    let match: Snap | undefined;
    if (enabled) {
      const radius = enterDistance * scale[axis];
      const sets = primary ? [moving[axis], primary[axis]] : [moving[axis]];
      match = nearestAlignment(delta, sets, referenceTargets[axis], radius, visible);
      if (!match && smart) {
        match = nearestAlignment(delta, sets, smartTargets[axis], radius, visible)
          ?? spacingSnap(axis, delta, cross, moving, visible, radius);
      }
      const pitch = grid?.[axis];
      if (!match && pitch) {
        const lead = moving[axis][0];
        const at = Math.round((lead + delta) / pitch) * pitch;
        if (Math.abs(at - lead - delta) <= radius) match = { value: at - lead, source: 'grid', at };
      }
      const held = active[axis];
      if (held?.source && Math.abs(delta - held.value) <= exitDistance * scale[axis]
        && (!match?.source || priority[match.source] >= priority[held.source])
        && (!held.peer || visible.has(held.peer))
        && (!held.neighbors || held.neighbors.every(peer => visible.has(peer))
          && spacingBand(axis, moving, cross, held.neighbors)[1] > spacingBand(axis, moving, cross, held.neighbors)[0])) match = held;
    }
    if (match) active[axis] = match;
    else delete active[axis];
    return { ...match, value: Math.round(match?.value ?? delta) };
  }
  return snap;
}
