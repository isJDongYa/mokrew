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
import { abortReason } from './slide-inputs.js';
import { pptxEffectPlayback, pptxVideoRoute, pptxCueStart, pptxAdvanceSettings } from '@mokrew/pptx-shared/pptx-timeline';
import { pptxTransitionDuration } from '@mokrew/pptx-shared/pptx-transition';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { playSlideEffect, slideAnimationMediaBookmark, slideAnimationTargets,
  slideEffectDuration, supportedSlideEffect } from './slide-animation-playback.js';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import { type AudioCue, type VideoPage } from './slide-video.js';

type Options = { settings: Fields; fallback: number; events: string; rounds: number; posters: boolean;
  media: (id: string) => Promise<{ url: string; blob: Blob }>; surface: (page: Fields) => Promise<HTMLElement>;
  check: () => void; signal: AbortSignal };
type Movie = { shape: Fields; start: number };
const transitions = new Set(['none','cut','fade','push','pull','cover','wipe']);

function shapes(page: Fields) {
  const result = new Map<string, Fields>();
  function add(shape: Fields) {
    if (shape.hidden) return;
    result.set(stringValue(shape.id), shape);
    records(shape.children).forEach(add);
  }
  records(page.elements).forEach(add);
  return result;
}

// The page number is an occurrence in the selected show. A custom show
// may intentionally repeat a slide. A separate stream addresses each
// clicked object (including manual media) and each ordinary click.
function inputEvents(source: string, count: number) {
  const events = new Map<string, number[]>();
  for (const line of source.trim().split(/[\r\n;；]+/u)) {
    if (!line.trim()) continue;
    const [key, ...values] = line.trim().split(/[\s,，]+/u);
    const times = values.map(Number);
    if (!key || !/^[1-9]\d*(?:\.\d+)?$/u.test(key) || Number(key.split('.')[0]) > count ||
      events.has(key) || !times.length || times.some((t, i) => !Number.isSafeInteger(t) || t < 0 || i && t < itemAt(times, i - 1)))
      throw new RangeError('按放映页序和毫秒填写点击时间，每页或每个对象一行，时间须递增。');
    events.set(key, times);
  }
  return events;
}

export function planVideo(pages: Fields[], options: Options) {
  const { settings, fallback, rounds, posters } = options;
  const durations = pages.map(page => {
    const timing = pptxAdvanceSettings(object(page.transition),settings.useTimings !== false);
    // A zero-duration page has no video frame. Use the duration entered
    // in the video export dialog, without changing the native transition.
    return timing.auto && timing.delay !== undefined && timing.delay > 0 ? timing.delay : fallback;
  });
  const outputs: VideoPage[] = [], audio: AudioCue[] = [];
  let start = 0;
  const route = pptxVideoRoute(options.events, durations, rounds);
  const events = inputEvents(route.events, route.pages.length);
  const used = new Set<string>();
  for (let round = 0; round < rounds; round++) for (const [index, visit] of route.pages.entries()) {
    const page = itemAt(pages, visit.page);
    const id = String(index + 1), duration = visit.duration;
    const transition = object(page.transition);
    const type = posters ? 'none' : stringValue(transition.type) || 'none';
    if (!transitions.has(type) || !posters && (transition.sound || transition.soundResourceId))
      throw new Error('放映第 ' + id + ' 页包含暂不支持的切换或音效。可选择静态页面导出。');
    const transitionMs = type === 'none' || (type === 'cut' && !transition.throughBlack) ? 0 : pptxTransitionDuration(transition);
    const objects = shapes(page);
    const effects = posters || settings.showAnimation === false ? [] : records(page.animations);
    const media = new Map<string, number>();
    const movies: Movie[] = [];
    const clicks = events.get(id) ?? [];
    if (clicks.some(t => t >= duration)) throw new RangeError('点击时间不得超过本页停留时间。');
    const objectClick = (target: string) => {
      const key = id + '.' + target, times = events.get(key);
      if (!times) return;
      if (times.length !== 1 || itemAt(times, 0) >= duration) throw new RangeError('同一对象仅支持一次页内触发。');
      used.add(key);
      return itemAt(times, 0);
    };
    if (!posters) for (const [key, shape] of objects) {
      if (!['video','audio'].includes(stringValue(shape.type))) continue;
      const playback = object(shape.playback), trim = object(shape.mediaTrim);
      if ((shape.shapeNarration ?? playback.narration) && settings.showNarration === false) continue;
      const at = playback.autoplay ? 0 : objectClick(key);
      if (at === undefined) continue;
      const offset = at + numeric(playback.startDelayMs);
      if (offset >= duration) throw new Error('播放页 ' + id + ' 的媒体在换页后才开始。');
      if (!shape.resourceId || shape.externalSource) throw new Error('视频导出只使用本地文稿内已嵌入的媒体。');
      media.set(key, offset);
      if (shape.type === 'video') movies.push({ shape, start: offset });
      if (playback.muted || playback.volume === 0) continue;
      const span = Math.max(1, numeric(playback.playAcrossSlides));
      const stop = start + route.pages.slice(index, index + span).reduce((sum, p) => sum + p.duration, 0);
      audio.push({ start: start + offset, stop, trim: numeric(trim.startMs), endTrim: numeric(trim.endMs),
        fadeIn:numeric(object(shape.mediaFade).inMs), fadeOut:numeric(object(shape.mediaFade).outMs),
        volume: typeof playback.volume === 'number' ? Math.min(1, Math.max(0, playback.volume / 100)) : .5,
        loop: playback.loop === true, load: async () => {
          options.check();
          const { blob } = await options.media(stringValue(shape.resourceId));
          return blob.arrayBuffer();
        } });
    }
    const starts = new Map<Fields, number>();
    const scheduled: Fields[] = [];
    for (const effect of effects) {
      if (pptxEffectPlayback(effect) !== 'direct' || !supportedSlideEffect(effect) || !objects.has(stringValue(effect.targetShapeId)))
        throw new Error('放映第 ' + id + ' 页存在无法还原的动画，请核对目标或改用静态页面。');
      if (effect.trigger === 'shapeClick') {
        const key = stringValue(effect.triggerShapeId);
        const times = events.get(id + '.' + key);
        if (!times) throw new Error('请给出对象 ' + id + '.' + key + ' 的点击毫秒数。');
        used.add(id + '.' + key);
        if (times.length && itemAt(times, times.length - 1) >= duration) throw new Error('对象触发必须在页内。');
        for (const [occurrence,t] of times.entries()) {
          if (scheduled.length >= 10000) throw new Error('单页动画事件太多。');
          const item = { ...effect, occurrence };
          scheduled.push(item);
          starts.set(item,t);
        }
        continue;
      } else if (effect.trigger === 'mediaBookmark') {
        const bookmark = slideAnimationMediaBookmark(effect, objects);
        const offset = bookmark && media.get(stringValue(bookmark.shape.id));
        if (!bookmark || offset === undefined) throw new Error('请指定书签所属媒体的开始时间。');
        const t = offset + bookmark.timeMs - numeric(object(bookmark.shape.mediaTrim).startMs);
        if (t < offset || t >= duration) throw new Error('书签在播放区间之外。');
        starts.set(effect, t);
      }
      scheduled.push(effect);
    }
    const needsInput = effects.some(e => e.trigger === 'onClick' || e.trigger === 'clickEffect');
    if (needsInput && !clicks.length) throw new Error('请填写放映第 ' + id + ' 页的动画点击时间。');
    if (needsInput) used.add(id);
    outputs.push({ duration: visit.output, pauses: visit.pauses, transition: type, transitionMs, direction: stringValue(transition.direction) || 'l',
      open: () => openScene(options, page, scheduled, clicks, starts, movies, duration) });
    start += duration;
  }
  for (const key of events.keys()) if (!used.has(key)) throw new Error('没有对应的点击目标 ' + key);
  return { pages: outputs, audio };
}

async function openScene(options: Options, page: Fields, effects: Fields[], clicks: number[],
  starts: Map<Fields, number>, movies: Movie[], duration: number) {
  options.check();
  const surface = await options.surface(page);
  const samples: { animation: Animation; start: number; end: number }[] = [];
  const videos: { media: HTMLVideoElement; ctx: CanvasRenderingContext2D; movie: Movie }[] = [];
  const find = (id: unknown) => surface.querySelector<HTMLElement>('[data-video-shape="' + CSS.escape(stringValue(id)) + '"]');
  const textLifetime=new AbortController();
  function close() {
    textLifetime.abort();
    for (const { animation } of samples) animation.cancel();
    for (const { media } of videos) { media.removeAttribute('src'); media.load() }
    surface.parentElement?.remove();
  }
  try {
    const first = new Set<HTMLElement>();
    const sequences = new Map<string, { start: number; end: number }>();
    let click = 0;
    for (const effect of effects) {
      const node = find(effect.targetShapeId);
      if (!node) throw new Error('找不到可绘制的动画对象。');
      const { targets, byParagraph, interval } = slideAnimationTargets(node, effect,textLifetime.signal);
      if (!targets.length) throw new Error('动画段落不可用。');
      const branch = effect.trigger === 'shapeClick' ? 'shape:' + effect.triggerShapeId + ':' + effect.occurrence : 'main';
      const trigger = branch === 'main' ? effect.trigger : effect.sequenceTrigger;
      const manual = (trigger === 'onClick' || trigger === 'clickEffect') && branch === 'main';
      const previous = sequences.get(branch);
      const gate = starts.get(effect) ?? 0;
      const base = manual ? clicks[click++] : pptxCueStart(trigger,previous,gate);
      const length = slideEffectDuration(effect);
      for (const [index, target] of targets.entries()) {
        const at = byParagraph && index && manual ? clicks[click++] : base;
        if (at === undefined) throw new Error('请为每次点击和分段动画分别填写时间。');
        const start = at + numeric(effect.delayMs) + (byParagraph && !manual && index ? index * length : interval*index);
        if (start >= duration || !Number.isFinite(start)) throw new Error('动画未在本页结束前触发，请调整停留时间。');
        if (!first.has(target) && effect.presetClass === 'entr') target.style.opacity = '0';
        first.add(target);
        const animations = playSlideEffect(target, surface, effect, 0, false);
        if (!animations.length) throw new Error('无法生成动画，请改用静态页面。');
        for (const animation of animations) {
          animation.pause();
          animation.currentTime = -1;
          samples.push({ animation, start, end: start + length });
        }
        if (effect.trigger !== 'mediaBookmark') sequences.set(branch, { start:start-interval*index, end: start + length });
      }
    }
    if (click !== clicks.length) throw new Error('点击次数与动画序列不匹配。');
    for (const movie of movies) {
      const target = find(movie.shape.id);
      if (!target) throw new Error('视频目标不可用。');
      const media = document.createElement('video');
      media.muted = true;
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      if (!ctx) throw new Error('视频画布不可用。');
      videos.push({ media, ctx, movie });
      const { url } = await options.media(stringValue(movie.shape.resourceId));
      if (!url.startsWith('blob:')) throw new Error('视频必须嵌入文稿。');
      media.src = url;
      await mediaReady(media, 'loadeddata', options.signal);
      canvas.width = Math.min(1920, media.videoWidth);
      canvas.height = Math.min(1080, media.videoHeight);
      canvas.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;display:none';
      target.append(canvas);
    }
    let prior = '', blob: Blob | undefined;
    return { close, draw: async (ms: number) => {
      options.check();
      const key = samples.map(({ start, end }) => ms < start ? '-' : ms >= end ? '+' : String(ms)).join(',');
      if (blob && key === prior && !videos.length) return blob;
      prior = key;
      for (const { animation, start } of samples) animation.currentTime = ms < start ? -1 : ms - start;
      for (const { media, ctx, movie } of videos) {
        const trim = object(movie.shape.mediaTrim), playback = object(movie.shape.playback);
        const first = numeric(trim.startMs) / 1000;
        const available = media.duration - numeric(trim.endMs) / 1000 - first;
        if (!(available > 0 && Number.isFinite(available))) throw new Error('视频裁剪时长无效。');
        const elapsed = (ms - movie.start) / 1000;
        if (elapsed < 0 || elapsed >= available && !playback.loop && playback.rewind) {
          ctx.canvas.style.display = 'none';
          continue;
        }
        const position = first + (playback.loop ? elapsed % available : Math.min(elapsed, Math.max(0, available - .001)));
        if (Math.abs(media.currentTime - position) > .0001) {
          media.currentTime = position;
          await mediaReady(media, 'seeked', options.signal);
        }
        ctx.canvas.style.display = 'block';
        ctx.drawImage(media, 0, 0, ctx.canvas.width, ctx.canvas.height);
      }
      blob = await exportOfficeObjectImage(surface, surface);
      return blob;
    } };
  } catch (error) { close(); throw error }
}

function mediaReady(media: HTMLMediaElement, event: 'loadeddata' | 'seeked', signal: AbortSignal) {
  signal.throwIfAborted();
  return new Promise<void>((resolve, reject) => {
    const events = new AbortController();
    const done = (error?: unknown) => { events.abort(); clearTimeout(timeout); if (error) reject(error); else resolve() };
    const timeout = setTimeout(() => done(new Error('本机媒体解码超时。')), 15000);
    media.addEventListener(event, () => done(), { signal: events.signal });
    media.addEventListener('error', () => done(new Error('无法解码文稿中的视频。')), { signal: events.signal });
    signal.addEventListener('abort', () => done(abortReason(signal)), { signal: events.signal });
  });
}
