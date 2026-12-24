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
/** Fit in shape-local units. A saved fontScale is a seed, never a ceiling.
 * Callers provide a complete line/column reflow for every distinct probe. */
export function solvePptxTextFit<T>(initial: number, measure: (scale:number) => T,
  fits: (measurement:T) => boolean, discrete = false) {
  const minimum = .01;
  const seed = Math.max(minimum, Math.min(1, Number.isFinite(initial) ? initial : 1));
  const probes: {scale: number; fits: boolean}[] = [];
  let best: {scale:number; layout:T} | undefined;
  const seen = new Map<number,boolean>();
  function probe(scale:number) {
    const known = seen.get(scale);
    if (known !== undefined) return known;
    const layout = measure(scale);
    const ok = fits(layout);
    probes.push({scale, fits:ok});
    seen.set(scale, ok);
    if (ok && (!best || best.scale < scale)) best = {scale, layout};
    if (!best && scale === minimum) best = {scale, layout};
    return ok;
  }
  function solution() {
    if (!best) probe(minimum);
    if (!best) throw new Error('Minimum text scale was not measured');
    return best;
  }
  if (!probe(1)) {
    let high = 1;
    if (discrete) {
      // A column jump can make a larger size fit after a smaller one failed.
      // Visit a bounded descending grid before refining the best interval.
      const candidates = new Set([seed,minimum]);
      for (let i = 1; i < 16; i++) candidates.add(1-i/16);
      for (const scale of [...candidates].sort((a,b) => b-a)) {
        if (probe(scale)) break;
        high = scale;
      }
    } else if (!probe(seed)) high = seed;
    let low = solution().scale;
    for (let step = 0; step < 10 && high-low > 1e-4; step++) {
      const candidate = (high + low) / 2;
      if (probe(candidate)) low = candidate;
      else high = candidate;
    }
  }
  const fitted = solution();
  return { ...fitted, probes, exhausted: !seen.get(fitted.scale) };
}
