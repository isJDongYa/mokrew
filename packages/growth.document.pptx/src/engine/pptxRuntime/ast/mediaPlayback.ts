const commonMediaPlaybackDefaults = Object.freeze({
  volume: 50, muted: false, playAcrossSlides: 1, showWhenStopped: true, loop: false, rewind: false,
});
const videoDefaults = Object.freeze({ ...commonMediaPlaybackDefaults, fullScreen: false });
const audioDefaults = Object.freeze({ ...commonMediaPlaybackDefaults, narration: false });

export function pptxMediaPlaybackDefaults(type: string) {
  return type === 'video' ? videoDefaults : audioDefaults;
}
