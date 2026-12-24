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
export type MediaPlayback = Readonly<{
  volume: number;
  muted: boolean;
  playAcrossSlides: number;
  showWhenStopped: boolean;
  loop: boolean;
  rewind: boolean;
  repeatTimes?: number;
  repeatCountIndefinite?: boolean;
  repeatDurationMs?: number;
  repeatDurationIndefinite?: boolean;
  autoplay?: boolean;
  startDelayMs?: number;
  fullScreen?: boolean;
  narration?: boolean;
}>;

const commonMediaPlaybackDefaults = Object.freeze({
  volume: 50, muted: false, playAcrossSlides: 1, showWhenStopped: true, loop: false, rewind: false,
});
const videoDefaults = Object.freeze({ ...commonMediaPlaybackDefaults, fullScreen: false });
const audioDefaults = Object.freeze({ ...commonMediaPlaybackDefaults, narration: false });

export function pptxMediaPlaybackDefaults(type: string) {
  return type === 'video' ? videoDefaults : audioDefaults;
}
