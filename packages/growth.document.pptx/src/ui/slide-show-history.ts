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
// A history entry belongs to an occurrence in the actual show order. Never keep
// an old surface, blob URL, player or event listener alive between occurrences.
export interface SlideMediaPosition {
  time: number;
  paused: boolean;
  rate: number;
  volume: number;
  muted: boolean;
}
export interface SlideStep {
  key: string;
  elapsed: number;
}
export interface SlideCheckpoint {
  steps: SlideStep[];
  media: Map<string, SlideMediaPosition>;
}
export const resumeSlideMedia = 'office-resume-slide-media';

export function slideShowHistory() {
  const pages = new Map<number, SlideCheckpoint>();
  const steps = new Map<string, { at: number; effects: Animation[] }>();
  let active: Animation[] | undefined;

  function run(key: string, actions: (() => void)[], elapsed = 0): void {
    // A repeated click on the same trigger supersedes its previous instance.
    remove(key);
    const effects: Animation[] = [];
    steps.set(key, { at: performance.now() - elapsed, effects });
    active = effects;
    try {
      for (const action of actions) action();
      if (elapsed) for (const animation of effects) animation.currentTime = elapsed;
    } finally { active = undefined }
  }
  function finish(key: string): void {
    const step = steps.get(key);
    if (!step) return;
    let elapsed = performance.now() - step.at;
    for (const animation of step.effects) {
      const end = animation.effect?.getComputedTiming().endTime;
      if (typeof end !== 'number' || !Number.isFinite(end) || !animation.playbackRate) continue;
      animation.finish();
      elapsed = Math.max(elapsed, end);
    }
    // A return to this slide must restore the completed click group too.
    step.at = performance.now() - elapsed;
  }
  function remove(key: string): void {
    for (const animation of steps.get(key)?.effects ?? []) animation.cancel();
    steps.delete(key);
  }
  function last(): string | undefined {
    let key: string | undefined;
    for (const id of steps.keys()) if (id !== 'entry' && !id.startsWith('bookmark:')) key = id;
    return key;
  }
  function leave(index: number, surface: HTMLElement): void {
    const now = performance.now();
    const media = new Map<string, SlideMediaPosition>();
    for (const player of surface.querySelectorAll<HTMLMediaElement>('.office-slide-media-frame audio,.office-slide-media-frame video')) {
      const id = player.closest<HTMLElement>('[data-presentation-shape]')?.dataset.presentationShape;
      if (!id || !player.readyState || !Number.isFinite(player.currentTime)) continue;
      media.set(id, { time: player.currentTime, paused: player.paused, rate: player.playbackRate,
        volume: player.volume, muted: player.muted });
    }
    pages.set(index, { steps: Array.from(steps, ([key, step]) => {
      // A blanket or a paused show can hold a group for longer than its whole
      // duration. Prefer the real animation clock over elapsed wall time.
      const clocks=step.effects.map(animation=>animation.currentTime).filter((time):time is number=>typeof time==='number');
      return { key, elapsed: clocks.length ? Math.max(...clocks) : now - step.at };
    }), media });
    for (const { effects } of steps.values()) for (const animation of effects) {
      if (animation.currentTime !== null) {
        try { animation.commitStyles() } catch { /* The outgoing target was detached. */ }
      }
      animation.cancel();
    }
    steps.clear();
  }
  return { leave, last, remove, run, finish, get: (index: number) => pages.get(index),
    track: (animations: Animation[]) => active?.push(...animations),
    dispose() {
      for (const key of steps.keys()) remove(key);
      pages.clear();
    } };
}
