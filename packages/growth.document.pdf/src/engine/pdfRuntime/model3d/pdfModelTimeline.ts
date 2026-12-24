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
export type PdfModelAnimation = { mode: 'Linear' | 'Oscillating'; speed: number; playCount: number; index: number };
export type PdfModelAnimationFrame = PdfModelAnimation & {
  elapsed: number;
  modelTime: number;
  duration: number | null;
  finished: boolean;
};

export function samplePdfModelTimeline(animation: PdfModelAnimation, elapsed: number, first: number, end: number):
  PdfModelAnimationFrame | undefined {
  const span = end - first;
  if (!(span > 0)) return;
  // PDF Table 9.37 uses a cosine rather than a linear ping-pong curve for Oscillating.
  const oscillating = animation.mode === 'Oscillating';
  const cycle = (oscillating ? 2 * Math.PI : span) / animation.speed;
  const duration = animation.playCount < 0 ? null : cycle * animation.playCount;
  if (!(cycle > 0) || !Number.isFinite(cycle) || (duration !== null && !Number.isFinite(duration))) return;
  const time = duration === null ? elapsed : Math.min(elapsed, duration);
  const finished = duration !== null && elapsed >= duration;
  const progress = finished ? (oscillating || !animation.playCount ? 0 : 1) : (time % cycle) / cycle;
  const modelTime = first + span * (oscillating ? (1 - Math.cos(progress * 2 * Math.PI)) / 2 : progress);
  return {...animation, elapsed:time, modelTime, duration, finished};
}
