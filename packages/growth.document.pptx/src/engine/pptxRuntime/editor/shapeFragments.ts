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
import type { Path2D as NativePath } from '@napi-rs/canvas';

type Canvas = Pick<typeof import('@napi-rs/canvas'), 'Path2D' | 'PathOp'>;
const limit = 256;
function check(size:number) {
  if (size > limit) throw new RangeError('The selected shapes produce too many separate fragments');
}
function filled(path: NativePath): boolean {
  const [left,top,right,bottom] = path.computeTightBounds();
  return right > left && bottom > top && path.toSVGString().length > 0;
}

// A Boolean operation can return several disconnected contours as one
// winding path. Emit an object per island and keep each interior hole with
// its surrounding island. Curves stay native throughout the partition.
function islands(canvas: Canvas, path: NativePath): NativePath[] {
  const contours = path.asWinding().toSVGString().split(/(?=M)/u).filter(Boolean);
  if (contours.length < 2) return [path];
  check(contours.length);
  const paths = contours.map(svg => new canvas.Path2D(svg));
  const bounds = paths.map(item => item.computeTightBounds());
  const containers = paths.map((part,index) => paths.flatMap((candidate,other) => {
    if (index === other) return [];
    const [x,y,r,b] = itemAt(bounds, index), [left,top,right,bottom] = itemAt(bounds, other);
    if (x < left || y < top || r > right || b > bottom) return [];
    return filled(new canvas.Path2D(part).op(candidate,canvas.PathOp.Difference)) ? [] : [other];
  }));
  return paths.flatMap((part,index) => {
    const depth = itemAt(containers, index).length;
    if (depth%2) return [];
    const island = new canvas.Path2D(part);
    for (const [n,parents] of containers.entries()) {
      if (parents.length===depth+1 && parents.includes(index)) island.op(itemAt(paths, n),canvas.PathOp.Difference);
    }
    return [island.asWinding()];
  });
}

export function splitShapeContours(canvas: Canvas, inputs: NativePath[]): NativePath[] {
  const { Difference, Intersect } = canvas.PathOp;
  let pieces: NativePath[] = [];
  for (const next of inputs) {
    const update: NativePath[] = [];
    const remainder = new canvas.Path2D(next);
    for (const existing of pieces) {
      const own = new canvas.Path2D(existing).op(next,Difference);
      const shared = new canvas.Path2D(existing).op(next,Intersect);
      if (filled(own)) update.push(own);
      if (filled(shared)) update.push(shared);
      remainder.op(existing,Difference);
    }
    if (filled(remainder)) update.push(remainder);
    check(update.length);
    pieces = update;
  }
  const split = pieces.flatMap(item => islands(canvas,item));
  check(split.length);
  return split;
}
