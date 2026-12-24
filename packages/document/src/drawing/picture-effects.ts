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
type Pixels = { width: number; height: number; data: Uint8ClampedArray };

/** Estimate the corrective rotation of scanned lines. Work on a bounded thumbnail. */
export function pictureCorrection({ width, height, data }: Pixels): number {
  if (Math.min(width, height) < 16) return 0;
  const gray = new Uint8Array(width * height);
  for (let p = 0; p < gray.length; p++) {
    const i = p * 4;
    const light = (itemAt(data, i) * 54 + itemAt(data, i+1) * 183 + itemAt(data, i+2) * 19) / 256;
    gray[p] = 255 - (255 - light) * itemAt(data, i+3) / 255;
  }
  // Horizontal contrast edges vote for straight lines. Skip the outer picture frame.
  const xs: number[] = [], ys: number[] = [];
  for (let y = 2; y < height-2; y++) {
    for (let x = 2; x < width-2; x++) {
      const i = y * width + x;
      const dy = Math.abs(itemAt(gray, i-width) - itemAt(gray, i+width));
      if (dy >= 40 && dy > Math.abs(itemAt(gray, i-1) - itemAt(gray, i+1))) {
        xs.push(x - width / 2); ys.push(y);
      }
    }
  }
  if (xs.length < Math.max(30, width / 3)) return 0;
  const bins = new Float64Array(width + height + 2);
  const stride = Math.ceil(xs.length / 24000);
  function projection(degrees: number) {
    bins.fill(0);
    const slope = Math.tan(degrees * Math.PI / 180);
    for (let i = 0; i < xs.length; i += stride) {
      const row = itemAt(ys, i) + width / 2 + itemAt(xs, i) * slope;
      const low = Math.floor(row);
      bins[low] = itemAt(bins, low) + (1 - (row - low));
      bins[low+1] = itemAt(bins, low+1) + (row - low);
    }
    let energy = 0;
    for (const count of bins) energy += count * count;
    return energy;
  }
  const upright = projection(0);
  let best = upright, degrees = 0, sum = 0;
  for (let d = -20; d <= 20; d++) {
    const score = projection(d);
    sum += score;
    if (score > best) { best = score; degrees = d }
  }
  const coarse = degrees;
  for (let i = -9; i <= 9; i++) {
    const d = coarse + i / 10;
    if (Math.abs(d) > 20) continue;
    const score = projection(d);
    if (score > best) { best = score; degrees = d }
  }
  return best > upright * 1.08 && best > sum / 41 * 1.3 ? degrees : 0;
}

/** Four-neighbour unsharp mask. Hidden colours must not bleed through an alpha edge. */
export function sharpenPicture({ width, height, data }: Pixels, amount: number): void {
  const row = width * 4;
  const original = data.slice();
  const weight = amount / 400;
  for (let y = 1; y < height-1; y++) {
    for (let i = y * row + 4; i < (y+1) * row - 4; i += 4) {
      if (!original[i+3]) continue;
      for (let c = i; c < i+3; c++) {
        const v = itemAt(original, c);
        const detail = (v - itemAt(original, c-row)) * itemAt(original, i-row+3) + (v - itemAt(original, c+row)) * itemAt(original, i+row+3)
          + (v - itemAt(original, c-4)) * itemAt(original, i-1) + (v - itemAt(original, c+4)) * itemAt(original, i+7);
        data[c] = v + detail * weight / 255;
      }
    }
  }
}

export function findBackground(image: Pixels, tolerance: number) {
  const { width,height,data } = image;
  const bins = new Map<number,{ count:number; red:number; green:number; blue:number }>();
  const perimeter = (visit: (index: number) => void) => {
    for (let x=0; x<width; x++) { visit(x); visit((height-1)*width+x) }
    for (let y=1; y<height-1; y++) { visit(y*width); visit(y*width+width-1) }
  };
  perimeter(index => {
    const i=index*4;
    if (itemAt(data, i+3) < 12) return;
    const red=itemAt(data, i),green=itemAt(data, i+1),blue=itemAt(data, i+2);
    const bin = (red>>4)<<8 | (green>>4)<<4 | (blue>>4);
    const row = bins.get(bin) ?? { count:0,red:0,green:0,blue:0 };
    row.count++; row.red+=red; row.green+=green; row.blue+=blue;
    bins.set(bin,row);
  });
  const ordered = [...bins.values()].sort((a,b) => b.count-a.count);
  const largest = ordered[0]?.count ?? 1;
  const palette = ordered.slice(0,6).filter(bin => bin.count > largest*.16)
    .map(bin => [bin.red/bin.count,bin.green/bin.count,bin.blue/bin.count] as const);
  const maximum = tolerance*tolerance*3;
  const states = new Uint8Array(width*height);
  const queue = new Uint32Array(states.length);
  let read=0,write=0,removed=0;
  function add(index: number) {
    if (states[index]) return;
    const i=index*4;
    const r=itemAt(data, i),g=itemAt(data, i+1),b=itemAt(data, i+2),a=itemAt(data, i+3);
    const similar = a<12 || palette.some(([red,green,blue]) =>
      (r-red)**2+(g-green)**2+(b-blue)**2 <= maximum);
    states[index] = similar ? 1 : 2;
    if (!similar) return;
    queue[write++] = index;
    if (a>=12) removed++;
  }
  perimeter(add);
  while (read<write) {
    const index=itemAt(queue, read++);
    const column=index%width;
    if (column) add(index-1);
    if (column<width-1) add(index+1);
    if (index>=width) add(index-width);
    if (index+width<states.length) add(index+width);
  }
  return { mask:states,remaining:states.length-write,removed };
}
