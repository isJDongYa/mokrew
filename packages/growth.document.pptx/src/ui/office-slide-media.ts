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
import { button, element, icon, updateIconButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type SlideMediaRange = {
  startMs: number;
  endMs: number;
  loop: boolean;
  repeatTimes?: number;
  repeatDurationMs?: number;
};

export const slideMediaReady = 'office-slide-media-ready';

export function createSlideEditorMediaControls(app: Workbench, name: string, initialVolume: number, toggle: () => void) {
  const local = (caption: [string, string]) => officeLabel(app, caption);
  const group = element('div', 'office-slide-media-controls');
  group.setAttribute('role', 'group');
  group.setAttribute('aria-label', name + ' · ' + local(['媒体预览', 'Media preview']));
  group.hidden = true;
  const playLabel = local(['播放预览', 'Play preview']);
  const pauseLabel = local(['暂停预览', 'Pause preview']);
  const play = button(playLabel, toggle, 'play');
  const time = element('output', 'office-slide-media-time');
  const range = (label: string, className: string, max: number) => {
    const input = element('input', className);
    input.type = 'range';
    input.min = '0';
    input.max = String(max);
    input.value = '0';
    input.setAttribute('aria-label', label);
    return input;
  };
  const seek = range(local(['播放进度', 'Seek media']), 'office-slide-media-seek', 0);
  seek.step = '.01';
  const volume = range(local(['预览音量', 'Preview volume']), 'office-slide-media-volume', 100);
  const clock = (seconds: number) => Math.floor(seconds / 60) + ':' + String(Math.floor(seconds % 60)).padStart(2, '0');
  const updateTime = (position: number, length: number) => {
    time.value = clock(position) + ' / ' + clock(length);
    seek.setAttribute('aria-valuetext', time.value);
  };
  const setVolume = () => volume.setAttribute('aria-valuetext', volume.value + '%');
  const reset = () => {
    updateIconButton(play, playLabel, 'play');
    seek.disabled = true;
    seek.value = '0';
    volume.valueAsNumber = Math.round(initialVolume * 100);
    updateTime(0, 0);
    setVolume();
  };
  reset();
  group.append(play, seek, time, icon('volume-2'), volume);
  for (const type of ['pointerdown', 'click', 'dblclick', 'contextmenu']) {
    group.addEventListener(type, event => event.stopPropagation());
  }
  group.addEventListener('keydown', event => {
    event.stopPropagation();
    if (event.key === 'Escape' && !event.isComposing) {
      event.preventDefault();
      group.closest<HTMLElement>('[data-slide-shape]')?.focus({ preventScroll: true });
    }
  });
  volume.addEventListener('input', setVolume);

  function bind(media: HTMLMediaElement, trim: SlideMediaRange, signal: AbortSignal): void {
    const events = { signal };
    let start = 0;
    let duration = 0;
    let dragPointer: number | undefined;
    const showPosition = () => {
      if (dragPointer !== undefined) return;
      const position = Math.max(0, Math.min(duration, media.currentTime - start));
      seek.valueAsNumber = position;
      updateTime(position, duration);
    };
    const updateDuration = () => {
      if (!Number.isFinite(media.duration)) return;
      start = Math.min(media.duration, Math.max(0, trim.startMs) / 1000);
      duration = Math.max(0, media.duration - Math.max(0, trim.endMs) / 1000 - start);
      seek.max = String(duration);
      seek.disabled = duration <= 0;
      showPosition();
    };
    const updatePlaying = () => {
      const paused = media.paused;
      const caption = paused ? playLabel : pauseLabel;
      if (play.getAttribute('aria-label') !== caption) updateIconButton(play, caption, paused ? 'play' : 'pause');
    };
    const updateVolume = () => {
      volume.valueAsNumber = Math.round((media.muted ? 0 : media.volume) * 100);
      setVolume();
    };
    const applyVolume = () => {
      media.volume = volume.valueAsNumber / 100;
      media.muted = false;
    };
    for (const event of ['loadedmetadata', 'durationchange']) media.addEventListener(event, updateDuration, events);
    for (const event of ['timeupdate', 'seeked']) media.addEventListener(event, showPosition, events);
    for (const event of ['play', 'pause', 'ended']) media.addEventListener(event, updatePlaying, events);
    media.addEventListener('volumechange', updateVolume, events);
    seek.addEventListener('pointerdown', event => {
      if (event.button === 0) dragPointer = event.pointerId;
    }, events);
    const finishSeek = (event: PointerEvent) => {
      if (event.pointerId !== dragPointer) return;
      dragPointer = undefined;
      showPosition();
    };
    window.addEventListener('pointerup', finishSeek, { capture: true, signal });
    window.addEventListener('pointercancel', finishSeek, { capture: true, signal });
    seek.addEventListener('input', () => {
      const position = Math.min(seek.valueAsNumber, Math.max(0, duration - .001));
      media.currentTime = start + position;
      updateTime(position, duration);
    }, events);
    volume.addEventListener('input', applyVolume, events);
    if (Math.abs(volume.valueAsNumber / 100 - (media.muted ? 0 : media.volume)) >= .005) applyVolume();
    updateDuration();
    updatePlaying();
  }

  return { group, bind, reset };
}

export function observeSlideMediaBookmark(media: HTMLMediaElement, timeMs: number, signal: AbortSignal,
  reached: () => void, trim: Pick<SlideMediaRange, 'startMs' | 'endMs'>): void {
  // A bookmark is a position in the original source. The initial seek to
  // the trim boundary must never trigger an earlier bookmark.
  if (signal.aborted || timeMs < trim.startMs) return;
  const time = timeMs / 1000;
  const events = { signal };
  let armed = media.currentTime <= time;
  let timer: number | undefined;
  const clear = () => window.clearTimeout(timer);
  const update = () => {
    clear();
    if (media.seeking || media.paused || media.readyState < media.HAVE_FUTURE_DATA || media.playbackRate <= 0) return;
    if (Number.isFinite(media.duration) && timeMs >= media.duration * 1000 - trim.endMs) return;
    const remaining = time - media.currentTime;
    if (remaining <= 0) {
      if (armed) {
        armed = false;
        reached();
      }
    } else {
      armed = true;
      timer = window.setTimeout(update, Math.min(2_147_483_647, Math.ceil(remaining * 1000 / media.playbackRate)));
    }
  };
  for (const event of ['playing', 'timeupdate', 'ratechange']) media.addEventListener(event, update, events);
  for (const event of ['pause', 'waiting', 'seeking', 'ended']) media.addEventListener(event, clear, events);
  media.addEventListener('seeked', () => {
    armed = media.currentTime <= time;
    update();
  }, events);
  signal.addEventListener('abort', clear, { once: true });
  update();
}

export function mountSlideMediaPlayback(media: HTMLMediaElement, range: SlideMediaRange, signal: AbortSignal,
  playbackFailed: () => void): void {
  const requestedStart = Math.max(0, range.startMs) / 1000;
  const removedTail = Math.max(0, range.endMs) / 1000;
  const totalPasses = range.repeatTimes ?? (range.loop || range.repeatDurationMs !== undefined ? Infinity : 1);
  const totalDuration = (range.repeatDurationMs ?? Infinity) / 1000;
  const video = media instanceof HTMLVideoElement && typeof media.requestVideoFrameCallback === 'function' ? media : undefined;
  const events = { signal };
  let deadline: number | undefined;
  let frame: number | undefined;
  let start = requestedStart;
  let clipEnd = Infinity;
  let end = Infinity;
  let remainingPasses = totalPasses;
  let remainingDuration = totalDuration;
  let completed = false;

  function clearClock(): void {
    window.clearTimeout(deadline);
    deadline = undefined;
    if (frame !== undefined) video?.cancelVideoFrameCallback(frame);
    frame = undefined;
  }

  function setBoundary(): void {
    const passLength = Math.min(remainingPasses, 1) * (clipEnd - start);
    end = start + Math.min(remainingDuration, passLength);
  }

  function finishPass(): void {
    clearClock();
    const consumed = end - start;
    remainingPasses -= Math.min(remainingPasses, 1);
    remainingDuration -= consumed;
    completed = !(consumed > 0 && remainingPasses > 0 && remainingDuration > 0);
    if (completed) {
      media.pause();
      media.dispatchEvent(new Event('slide-clip-finished'));
    }
    else setBoundary();
    if (media.currentTime !== start) media.currentTime = start;
    if (!completed && media.paused)
      void media.play().catch(() => { if (!signal.aborted) playbackFailed() });
  }

  function advancing(): boolean {
    return !media.paused && !media.seeking && media.readyState >= media.HAVE_FUTURE_DATA && media.playbackRate > 0;
  }

  function scheduleDeadline(): void {
    window.clearTimeout(deadline);
    deadline = undefined;
    if (!advancing() || !Number.isFinite(end)) return;
    const remaining = (end - media.currentTime) / media.playbackRate;
    if (remaining <= 0) { finishPass(); return }
    deadline = window.setTimeout(scheduleDeadline, Math.min(2_147_483_647, Math.ceil(remaining * 1000)));
  }

  function watchFrames(): void {
    if (!video || frame !== undefined || !advancing() || !Number.isFinite(end)) return;
    frame = video.requestVideoFrameCallback(() => {
      frame = undefined;
      if (!advancing()) return;
      if (media.currentTime >= end) finishPass();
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
    else if (media.currentTime >= end) {
      if (end <= start) media.pause();
      if (media.currentTime !== start) media.currentTime = start;
    }
  }

  signal.addEventListener('abort', () => {
    clearClock();
    media.pause();
    media.removeAttribute('src');
    media.load();
  }, { once: true });

  if (!requestedStart && !removedTail && range.repeatTimes === undefined && range.repeatDurationMs === undefined) {
    media.loop = range.loop;
    return;
  }

  const readDuration = () => {
    if (media.readyState < media.HAVE_METADATA || !Number.isFinite(media.duration)) return;
    start = Math.min(requestedStart, media.duration);
    clipEnd = Math.max(start, media.duration - removedTail);
    setBoundary();
    keepPositionInRange();
    updateClock();
  };
  media.addEventListener('loadedmetadata', readDuration, events);
  media.addEventListener('durationchange', readDuration, events);
  media.addEventListener('play', () => {
    if (completed) {
      remainingPasses = totalPasses;
      remainingDuration = totalDuration;
      completed = false;
      setBoundary();
    }
    keepPositionInRange();
  }, events);
  media.addEventListener('playing', updateClock, events);
  media.addEventListener('seeked', updateClock, events);
  media.addEventListener('ratechange', updateClock, events);
  media.addEventListener('timeupdate', updateClock, events);
  media.addEventListener('pause', clearClock, events);
  media.addEventListener('waiting', clearClock, events);
  media.addEventListener('seeking', () => { clearClock(); keepPositionInRange() }, events);
  media.addEventListener('ended', finishPass, events);
}

// Give audio spanning several occurrences its own clock. The visual slide and
// its animations are still disposed at every page boundary.
export function slideShowAudio(stage:HTMLElement) {
  const bank: HTMLDivElement & { moveBefore?(node: Node, before: Node | null): void } =
    element('div','office-show-continuous-audio');
  bank.hidden=true;
  stage.append(bank);
  const tracks=new Set<{source:number;span:number;region:HTMLElement;controller:AbortController;audio?:HTMLAudioElement}>();
  let source=-1;
  function jump(index:number) {
    for(const track of tracks) {
      const audio=track.audio ?? track.region.querySelector('audio');
      if(index>track.source && index<track.source+track.span && audio && !audio.paused && !audio.ended) {
        if(!track.audio) {
          track.audio=audio;
          audio.controls=false;
          audio.tabIndex=-1;
          // Atomic moves keep the decoder, buffer and currentTime intact.
          if(typeof bank.moveBefore==='function')bank.moveBefore(audio,null);
          else {
            bank.append(audio);
            if(audio.paused)void audio.play().catch(()=>{});
          }
        }
      } else {
        track.controller.abort();
        track.audio?.remove();
        tracks.delete(track);
      }
    }
    source=index;
  }
  return { jump, mount(region:HTMLElement,span:number,visible?:Promise<void>) {
    const controller=new AbortController();
    const attach=()=>{ if(region.isConnected)tracks.add({source,span,region,controller}) };
    if(visible)void visible.then(attach);
    else tracks.add({source,span,region,controller});
    return controller.signal;
  }};
}

// Drive the audio gain from the clip's timeline; seeking, pausing and playing
// a loop should never alter the volume slider or the document's volume.
export function mountSlideFade(media:HTMLMediaElement, trim:SlideMediaRange, startMs:number, endMs:number, signal:AbortSignal) {
  if (!(startMs>0 || endMs>0)) return;
  let context:AudioContext|undefined;
  let gain:GainNode|undefined;
  const adjust=()=>{
    if (signal.aborted || !Number.isFinite(media.duration) || media.paused || media.playbackRate<=0) return;
    if (!context || !gain) {
      context=new AudioContext();
      gain=context.createGain();
      context.createMediaElementSource(media).connect(gain).connect(context.destination);
    }
    if (context.state==='suspended') void context.resume();
    const now=context.currentTime, param=gain.gain;
    const first=trim.startMs/1000, last=media.duration-trim.endMs/1000;
    const at=Math.max(first,Math.min(media.currentTime,last)), speed=media.playbackRate;
    const rise=Math.min(last,first+startMs/1000), fall=Math.max(rise,last-endMs/1000);
    param.cancelScheduledValues(now);
    param.setValueAtTime(at<rise?(at-first)/(rise-first):at>fall?(last-at)/(last-fall):1,now);
    if (at<rise) param.linearRampToValueAtTime(1,now+(rise-at)/speed);
    if (endMs>0) {
      if(at<fall)param.setValueAtTime(1,now+(fall-at)/speed);
      param.linearRampToValueAtTime(0,now+(last-at)/speed);
    }
  };
  for(const type of ['playing','seeked','ratechange','timeupdate'])media.addEventListener(type,adjust,{signal});
  signal.addEventListener('abort',()=>{if(context)void context.close()},{once:true});
}
