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
import { isList } from '@mokrew/contracts/field-values';
export * from './pptx-effect-presets.js';
import { pptxEffectPreset } from './pptx-effect-presets.js';
type Timing = {
  repeatCount?: string | number; repeatTimes?: number; autoReverse?: boolean;
  trigger?: string; sequenceTrigger?: string; triggerShapeId?: string;
  mediaBookmarkTrigger?: { mediaShapeId?: string; bookmarkName?: string };
  delayMs?: number; durationMs?: number;
};
type Effect = Timing & {
  id: string; targetShapeId?: string; preset?: string; presetClass?: string; presetSubtype?: string | number;
  paragraphBuild?: string; paragraphStart?: number; paragraphEnd?: number; textIntervalMs?: number;
  timingOnly?: boolean; color?: string; motionPath?: string;
};
type ObjectText = { id: string; children?: readonly ObjectText[]; text?: string; textBody?: { paragraphs: { readonly length: number } } };
type Transition = { advanceAfterMs?: number; advanceOnClick?: boolean };
type Interval = {start:number;end:number};
const letters = new Intl.Segmenter(undefined,{granularity:'grapheme'});
export function pptxLetterUnits(value:string):string[] {
  return Array.from(letters.segment(value),item=>item.segment);
}
const ms = (value:unknown) => typeof value === 'number' && Number.isFinite(value) ? Math.max(0,value) : 0;

export function pptxEffectDuration(effect:Timing):number {
  const repeat = effect.repeatCount === 'indefinite' ? Infinity : Math.max(1,ms(effect.repeatTimes));
  return Math.max(1,ms(effect.durationMs)) * repeat * (effect.autoReverse === true ? 2 : 1);
}

export function pptxCueStart(trigger:unknown, previous:Interval | undefined, gate = 0) {
  if (!previous) return gate;
  if (trigger === 'afterPrevious' || trigger === 'afterEffect') return previous.end;
  if (trigger === 'withPrevious' || trigger === 'withEffect') return previous.start;
  return gate;
}

// A branch has its own time origin. Absolute start times never depend on how
// many animation frames were painted between input events.
export function pptxEffectTimeline<T extends Timing>(effects:readonly T[], length:(effect:T)=>number = pptxEffectDuration) {
  let group = 0;
  const previous = new Map<string,Interval>();
  return effects.map(effect=>{
    const byShape = effect.trigger === 'shapeClick', byMedia = effect.trigger === 'mediaBookmark';
    const trigger = byShape ? effect.sequenceTrigger : effect.trigger;
    if (!byShape && !byMedia && (trigger === 'onClick' || trigger === 'clickEffect')) group++;
    const bookmark = effect.mediaBookmarkTrigger;
    const branch = byShape ? 'trigger:'+String(effect.triggerShapeId ?? '')
      : byMedia ? 'bookmark:'+String(bookmark?.mediaShapeId ?? '')+':'+String(bookmark?.bookmarkName ?? '') : 'click:'+group;
    const at = pptxCueStart(trigger,previous.get(branch));
    const delay = ms(effect.delayMs), duration = ms(effect.durationMs ?? 500);
    const start = at + delay, end = start + length(effect);
    previous.set(branch,{start,end});
    return {branch,start,end,delay,duration};
  });
}

export function pptxSlideSchedule(slide:{ elements: readonly ObjectText[]; animations: readonly Effect[] }, enabled = true) {
  const objects = new Map<string,ObjectText>();
  function visit(shapes:readonly ObjectText[]) {
    for (const shape of shapes) {
      objects.set(String(shape.id),shape);
      if (isList(shape.children)) visit(shape.children);
    }
  }
  if (isList(slide.elements)) visit(slide.elements);
  const expanded: {effect:Effect; paragraph?:number; warning?:string}[] = [];
  for (const effect of isList(slide.animations) ? slide.animations : []) {
    const shape = objects.get(String(effect.targetShapeId));
    const paragraphs = shape?.textBody?.paragraphs;
    const count = isList(paragraphs) ? paragraphs.length : 0;
    const paragraph = effect.paragraphBuild === 'p' && effect.presetClass === 'entr';
    const start = typeof effect.paragraphStart === 'number' ? effect.paragraphStart : undefined;
    const first = start ?? 0;
    const last = start !== undefined ? Number(effect.paragraphEnd ?? first) : count - 1;
    if (!shape || (paragraph || start !== undefined) && (first < 0 || last < first || last >= count)) {
      expanded.push({effect,warning:!shape ? 'missing-target' : 'missing-paragraph'});
    } else if (paragraph) {
      const click = effect.trigger === 'onClick' || effect.trigger === 'clickEffect';
      for (let i = first; i <= last; i++) {
        expanded.push({paragraph:i,effect:i !== first && !click ? {...effect,
          ...(effect.trigger === 'shapeClick' ? {sequenceTrigger:'afterPrevious'} : {trigger:'afterPrevious'}),delayMs:0} : effect});
      }
    } else expanded.push({effect});
    if (expanded.length > 10000) throw new RangeError('动画分段超过单页计算上限。');
  }
  const times = pptxEffectTimeline(expanded.map(item=>item.effect),effect=>{
    const duration=pptxEffectDuration(effect);
    if(typeof effect.textIntervalMs!=='number')return duration;
    const text=String(objects.get(String(effect.targetShapeId))?.text??'');
    return duration+Math.max(0,pptxLetterUnits(text.replace(/[\r\n]/gu,'')).length-1)*effect.textIntervalMs;
  });
  return expanded.map(({effect,paragraph,warning},index)=>{
    const timing = times[index];
    if (!timing) throw new Error('Missing effect timing');
    const {branch,start,end,delay,duration} = timing;
    // A native no-op fade still consumes its click and interval in the
    // slideshow. Keep those distinct from a skipped, unsupported effect.
    const playback = pptxEffectPlayback(effect);
    const timingOnly = effect.timingOnly === true && !effect.color;
    const skipped = playback === 'unavailable' && !timingOnly;
    return {animationId:effect.id,shapeId:effect.targetShapeId,paragraph:paragraph ?? effect.paragraphStart,
      paragraphEnd:paragraph ?? effect.paragraphEnd,branch,delay,duration,
      start:Number.isFinite(start) ? start : null, end:Number.isFinite(end) ? end : null,
      enabled:enabled && !warning && !skipped && Number.isFinite(start),
      playback, ...(timingOnly ? {timingOnly:true} : {}),
      ...(warning ? {warning} : !Number.isFinite(start) ? {warning:'unbounded-predecessor'}
        : skipped ? {warning:'unavailable-effect'} : !Number.isFinite(end) ? {warning:'unbounded-repeat'} : {})};
  });
}

export function pptxAdvanceSettings(transition:Transition, useTimings:boolean) {
  const after = transition.advanceAfterMs;
  const specified = typeof after === 'number' && Number.isSafeInteger(after) && after >= 0;
  return {click:transition.advanceOnClick !== false, auto:useTimings && specified,
    delay:specified ? after : undefined, origin:'slide-entry', disabled:specified && !useTimings};
}

// Each entry owns its timer. Even a queued callback from a retired occurrence
// cannot advance the next page. Pausing keeps exactly the unelapsed portion.
export function pptxAdvanceClock(clock:{now:()=>number; set:(run:()=>void,delay:number)=>number; clear:(id:number)=>void}) {
  let generation = 0, due = 0, remaining = 0, timer:number | undefined, finish:(()=>void) | undefined;
  function disarm() {
    generation++;
    if (timer !== undefined) clock.clear(timer);
    timer = undefined;
  }
  function cancel() { disarm(); finish = undefined }
  function resume() {
    if (!finish || timer !== undefined) return;
    const token = ++generation;
    due = clock.now()+remaining;
    function fire() {
      if (generation !== token || !finish) return;
      const delay = due-clock.now();
      if (delay>0) { timer = clock.set(fire,Math.min(2147483647,Math.ceil(delay))); return }
      const run = finish;
      cancel();
      run();
    }
    timer = clock.set(fire,Math.min(2147483647,Math.ceil(remaining)));
  }
  function pause() {
    if (timer === undefined) return;
    remaining = Math.max(0,due-clock.now());
    disarm();
  }
  function enter(transition:Transition, active:boolean, next:()=>void, paused = false) {
    cancel();
    const settings = pptxAdvanceSettings(transition,active);
    if (!settings.auto || settings.delay === undefined) return;
    remaining = settings.delay;
    finish = next;
    if (!paused) resume();
  }
  return { enter, pause, resume, cancel,
    remaining:()=>!finish ? undefined : timer===undefined ? remaining : Math.max(0,due-clock.now()) };
}

export type PptxPause = { at: number; duration: number };
export function pptxVideoTime(outputMs: number, pauses: readonly PptxPause[]) {
  let ms = outputMs;
  for (const pause of pauses) {
    if (ms <= pause.at) break;
    ms = Math.max(pause.at, ms - pause.duration);
  }
  return ms;
}

// Occurrences are numbered in the supplied route, so returning to the same
// slide need not reuse its previous clicks. All inputs use the unpaused clock.
export function pptxVideoRoute(source: string, durations: readonly number[], rounds: number) {
  if (!Number.isSafeInteger(rounds) || rounds < 1 || rounds > 100 || !durations.length)
    throw new RangeError('须指定 1 到 100 次完整播放。');
  if (source.length > 65536) throw new RangeError('播放事件过多。');
  let route: number[] | undefined;
  const pauses = new Map<number, PptxPause[]>(), endings = new Map<number, number>();
  const clicks: string[] = [];
  for (const line of source.trim().split(/[\r\n;；]+/u)) {
    if (!line.trim()) continue;
    const [command = '', ...args] = line.trim().split(/[\s,，]+/u);
    const values = args.map(Number);
    if (/^\d/u.test(command)) { clicks.push(line); continue }
    if (args.some((s,i) => !/^\d+$/u.test(s) || !Number.isSafeInteger(values[i]))) throw new Error('播放事件须使用整数。');
    const [index,at,duration] = values;
    if (command === 'route' || command === '顺序') {
      if (route || !values.length || values.some(x => x < 1 || x > durations.length)) throw new Error('请指定一条有效的放映顺序。');
      route = values;
    } else if (index && (command === 'pause' || command === '暂停') && values.length === 3 && at !== undefined && duration) {
      const list = pauses.get(index) ?? [];
      const previous = list.at(-1);
      if (previous && at <= previous.at) throw new Error('暂停时刻须递增。');
      list.push({at,duration});
      pauses.set(index,list);
    } else if (index && (command === 'end' || command === '结束') && values.length === 2 && at && !endings.has(index)) {
      endings.set(index,at);
    } else throw new Error('检查播放顺序、暂停和结束时间。');
  }
  const count = route?.length ?? durations.length;
  if (count * rounds > 54000) throw new RangeError('放映页数超出本机导出上限。');
  for (const index of [...pauses.keys(),...endings.keys()]) if (index > count) throw new Error('播放事件没有对应的页面。');
  let total = 0;
  const pages = Array.from({ length: count }, (_,i) => {
    const page = (route?.[i] ?? i+1)-1;
    const duration = endings.get(i+1) ?? durations[page];
    const stops = pauses.get(i+1) ?? [];
    if (duration === undefined || !Number.isSafeInteger(duration) || duration <= 0 || stops.some(x => x.at >= duration)) throw new RangeError('暂停必须落在页面结束之前。');
    const output = stops.reduce((ms,stop) => ms + stop.duration, duration);
    total += output;
    return {page,duration,pauses:stops,output};
  });
  if (!Number.isSafeInteger(total) || total * rounds > 1800000) throw new RangeError('视频总时长不得超过 30 分钟。');
  return { pages, total:total * rounds, events: clicks.join('\n') };
}

export function pptxInsertAudioPauses(samples: Float32Array, samplesPerMs: number,
  pages: readonly {duration: number; pauses?: readonly PptxPause[]}[]) {
  let content = 0;
  const gaps: PptxPause[] = [];
  for (const page of pages) {
    let paused = 0;
    for (const gap of page.pauses ?? []) {
      gaps.push({ at: (content + gap.at) * samplesPerMs, duration: gap.duration * samplesPerMs });
      paused += gap.duration;
    }
    content += page.duration - paused;
  }
  // Move each uninterrupted interval once, including audio spanning pages.
  let read = content * samplesPerMs, write = samples.length;
  for (const gap of gaps.reverse()) {
    write -= read - gap.at;
    samples.copyWithin(write, gap.at, read);
    samples.fill(0, write - gap.duration, write);
    write -= gap.duration;
    read = gap.at;
  }
}

export function pptxEffectPlayback(effect: Partial<Effect>) {
  const preset = String(effect.preset);
  const definition=pptxEffectPreset(preset);
  if (definition && definition.presetClass===effect.presetClass && !definition.colorAttribute &&
    !['fly-in','fly-out','crawl-in','crawl-out'].includes(preset)) return 'direct';
  if (effect.presetClass === 'entr') {
    if (preset === 'fly-in' || preset === 'crawl-in') return [1,2,3,4,6,8,9,12].includes(Number(effect.presetSubtype ?? 4)) ? 'direct' : 'vertical-fallback';
    return 'appear-fallback';
  }
  if (effect.presetClass === 'exit') return definition ? 'direct' : 'disappear-fallback';
  if (effect.presetClass === 'emph' && /^#[0-9a-f]{6}$/iu.test(String(effect.color))) return 'direct';
  if (effect.presetClass === 'path' && typeof effect.motionPath === 'string' &&
    effect.motionPath.length <= 24000 && /^M[MLCZE\d.+\-\s]+$/iu.test(effect.motionPath.trim())) return 'direct';
  return 'unavailable';
}
