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
