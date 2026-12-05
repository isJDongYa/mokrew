type SlideMediaRange = { startMs: number; endMs: number; loop: boolean };

export function mountSlideMediaPlayback(media: HTMLMediaElement, range: SlideMediaRange, signal: AbortSignal,
  playbackFailed: () => void): void {
  const requestedStart = Math.max(0, range.startMs) / 1000;
  const removedTail = Math.max(0, range.endMs) / 1000;
  const video = media instanceof HTMLVideoElement && typeof media.requestVideoFrameCallback === 'function' ? media : undefined;
  const events = { signal };
  let deadline: number | undefined;
  let frame: number | undefined;
  let start = requestedStart;
  let end = Infinity;

  function clearClock(): void {
    window.clearTimeout(deadline);
    deadline = undefined;
    if (frame !== undefined) video?.cancelVideoFrameCallback(frame);
    frame = undefined;
  }

  function rewind(): void {
    clearClock();
    if (!range.loop || end <= start) media.pause();
    if (media.currentTime !== start) media.currentTime = start;
  }

  function advancing(): boolean {
    return !media.paused && !media.seeking && media.readyState >= media.HAVE_FUTURE_DATA && media.playbackRate > 0;
  }

  function scheduleDeadline(): void {
    window.clearTimeout(deadline);
    deadline = undefined;
    if (!advancing() || !Number.isFinite(end)) return;
    const remaining = (end - media.currentTime) / media.playbackRate;
    if (remaining <= 0) { rewind(); return }
    deadline = window.setTimeout(scheduleDeadline, Math.min(2_147_483_647, Math.ceil(remaining * 1000)));
  }

  function watchFrames(): void {
    if (!video || frame !== undefined || !advancing() || !Number.isFinite(end)) return;
    frame = video.requestVideoFrameCallback(() => {
      frame = undefined;
      if (!advancing()) return;
      if (media.currentTime >= end) rewind();
      else watchFrames();
    });
  }

  function updateClock(): void {
    scheduleDeadline();
    watchFrames();
  }

  function keepPositionInRange(): void {
    if (media.readyState < media.HAVE_METADATA) return;
    if (media.currentTime < start) media.currentTime = start;
    else if (media.currentTime >= end) rewind();
  }

  signal.addEventListener('abort', () => {
    clearClock();
    media.pause();
    media.removeAttribute('src');
    media.load();
  }, { once: true });

  if (!requestedStart && !removedTail) {
    media.loop = range.loop;
    return;
  }

  const readDuration = () => {
    if (media.readyState < media.HAVE_METADATA) return;
    start = Math.min(requestedStart, media.duration);
    end = Math.max(start, media.duration - removedTail);
    keepPositionInRange();
    updateClock();
  };
  media.addEventListener('loadedmetadata', readDuration, events);
  media.addEventListener('durationchange', readDuration, events);
  media.addEventListener('play', keepPositionInRange, events);
  media.addEventListener('playing', updateClock, events);
  media.addEventListener('seeked', updateClock, events);
  media.addEventListener('ratechange', updateClock, events);
  media.addEventListener('timeupdate', updateClock, events);
  media.addEventListener('pause', clearClock, events);
  media.addEventListener('waiting', clearClock, events);
  media.addEventListener('seeking', () => { clearClock(); keepPositionInRange() }, events);
  media.addEventListener('ended', () => {
    rewind();
    if (range.loop && end > start) void media.play().catch(() => { if (!signal.aborted) playbackFailed() });
  }, events);
}
