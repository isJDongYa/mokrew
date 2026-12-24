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
// Keep generated paragraph and text addresses positive and distinct from
// the high-bit addresses used for synthetic or previously imported nodes.
export function nativeWordIdValue(value: number): number {
  return (value & 0x3fff_ffff) | 0x4000_0000;
}

type Point = { paragraphId: string; offset: number; affinity?: 'backward' | 'forward' };
export type WordPositionChange = Readonly<{ kind: 'text' | 'split' | 'join'; paragraphId: string; start: number; end: number;
  inserted: number; nextParagraphId?: string }>;

export function mapWordPoint(point: Point, changes: readonly WordPositionChange[]): Point {
  let { paragraphId, offset } = point;
  const forward = point.affinity !== 'backward';
  for (const change of changes) {
    if (change.kind === 'join') {
      if (paragraphId === change.nextParagraphId) {
        paragraphId = change.paragraphId;
        offset += change.start;
      }
      continue;
    }
    if (paragraphId !== change.paragraphId || offset < change.start || offset === change.start && !forward) continue;
    if (change.kind === 'split' && change.nextParagraphId) {
      if (offset < change.end && !forward) offset = change.start;
      else {
        paragraphId = change.nextParagraphId;
        offset = Math.max(0, offset - change.end);
      }
    } else if (offset >= change.end) offset += change.inserted - (change.end - change.start);
    else offset = change.start + (forward ? change.inserted : 0);
  }
  return Object.freeze({ ...point, paragraphId, offset });
}

// An unconfirmed composition can follow disjoint edits only. A changed
// selection, a removed paragraph or an unknown structural step requires a
// fresh choice of editing target, even when the resulting words look equal.
export function mapWordComposition(range: {start:Point; end:Point; backward?:boolean},
  changes:readonly WordPositionChange[]) {
  let {start,end} = range;
  if (start.paragraphId !== end.paragraphId || start.offset > end.offset || !changes.length) return;
  for (const change of changes) {
    if (change.kind !== 'text') return;
    if (start.paragraphId !== change.paragraphId) continue;
    const insertion = change.start === change.end;
    if (insertion ? change.start >= start.offset && change.start <= end.offset
      : change.start < end.offset && change.end > start.offset ||
        start.offset === end.offset && change.start <= start.offset && change.end > start.offset) return;
    // A replacement beginning exactly after the selected text does not
    // belong to it. In particular, do not expand the end into that edit.
    if (change.start >= end.offset) continue;
    start = mapWordPoint(start,[change]);
    end = mapWordPoint(end,[change]);
  }
  return { ...range, start, end };
}
