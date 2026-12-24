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
import { motionSettings, motionAxes, parseMotionPath } from './slide-motion-coordinates.js';
import { animateCounter,effectFrames,emphasize,revealEffect } from './slide-effect-frames.js';
import { pptxEffectPlayback, pptxEffectPreset, pptxEffectTimeline, pptxEffectDuration, pptxLetterUnits } from '@mokrew/pptx-shared/pptx-timeline';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { transitionStart } from './slide-transition-player.js';
import { mountSlideMediaPlayback, observeSlideMediaBookmark } from './office-slide-media.js';

export function slideAnimationMediaBookmark(effect: Fields, shapes: ReadonlyMap<string, Fields>) {
  if (effect.trigger !== 'mediaBookmark') return;
  const trigger = object(effect.mediaBookmarkTrigger);
  const shape = shapes.get(stringValue(trigger.mediaShapeId));
  const name = stringValue(trigger.bookmarkName);
  if (!shape?.resourceId || !name || !['video', 'audio'].includes(stringValue(shape.type))) return;
  const bookmark = records(shape.mediaBookmarks).find(item => item.name === name);
  if (typeof bookmark?.timeMs !== 'number' || !Number.isFinite(bookmark.timeMs) || bookmark.timeMs < 0) return;
  return { shape, name, timeMs: bookmark.timeMs };
}

// Use the same reveal geometry in the editor and the show. The point count stays
// constant across keyframes so Chromium interpolates each clip rather than jumping.
function entranceClip(preset: string): Keyframe[] | undefined {
  if (preset === 'blinds' || preset === 'wipe') return transitionStart(preset, 'u', 0, 0, {});
  if (preset === 'box') return [{ clipPath: 'inset(50%)' }, { clipPath: 'inset(0)' }];
  if (preset === 'diamond') return [
    { clipPath: 'polygon(50% 50%, 50% 50%, 50% 50%, 50% 50%)' },
    { clipPath: 'polygon(50% -50%, 150% 50%, 50% 150%, -50% 50%)' },
  ];
  if (preset === 'strips') {
    const edge = (left: number) => {
      const points = ['-100% 0'];
      for (let i = 0; i < 10; i++) {
        const x = left - i * 10;
        points.push(x + '% ' + i * 10 + '%', x + '% ' + (i + 1) * 10 + '%');
      }
      return 'polygon(' + points.join(', ') + ', -100% 100%)';
    };
    return [{ clipPath: edge(0) }, { clipPath: edge(190) }];
  }
  if (preset === 'wheel') return Array.from({ length: 13 }, (_, frame) => {
    const points = ['50% 50%'];
    for (let spoke = 0; spoke < 4; spoke++) {
      for (let step = 0; step <= 12; step++) {
        const theta = (spoke + Math.min(step, frame) / 12) * Math.PI / 2;
        points.push((50 + 75 * Math.sin(theta)) + '% ' + (50 - 75 * Math.cos(theta)) + '%');
      }
      points.push('50% 50%');
    }
    return { clipPath: 'polygon(' + points.join(', ') + ')' };
  });
  return undefined;
}

export const slideEffectDuration = pptxEffectDuration;

export function supportedSlideEffect(effect: Fields): boolean {
  return ['entr', 'exit'].includes(stringValue(effect.presetClass))
    || effect.presetClass === 'emph' && pptxEffectPlayback(effect)==='direct'
    || effect.presetClass === 'path' && Boolean(effect.motionPath);
}

function textAnimationUnits(paragraphs:HTMLElement[],signal:AbortSignal) {
  const targets:HTMLElement[]=[];
  for(const paragraph of paragraphs)for(const segment of paragraph.children) {
    if(segment.classList.contains('slide-paragraph-marker'))continue;
    const existing=segment.querySelectorAll<HTMLElement>(':scope > [data-animation-glyph]');
    if(existing.length) {targets.push(...existing);continue}
    const original=segment.firstChild;
    if(!original || original.nodeType!==Node.TEXT_NODE || original.nextSibling)continue;
    const spans=pptxLetterUnits(original.textContent??'').map(text=>{
      const span=segment.ownerDocument.createElement('span');
      span.dataset.animationGlyph='';
      span.textContent=text;
      return span;
    });
    if(!spans.length)continue;
    segment.replaceChildren(...spans);
    targets.push(...spans);
    signal.addEventListener('abort',()=>{
      if(segment.firstChild===spans[0])segment.replaceChildren(original);
    },{once:true});
  }
  return targets;
}
export function slideAnimationTargets(node: HTMLElement, effect: Fields,signal:AbortSignal) {
  const paragraphs = [...node.querySelectorAll<HTMLElement>(':scope > .slide-text-box .slide-text-paragraph')];
  if(typeof effect.textIntervalMs==='number' && effect.presetClass==='entr') {
    const lines=typeof effect.paragraphStart==='number'
      ? paragraphs.slice(effect.paragraphStart,numeric(effect.paragraphEnd??effect.paragraphStart)+1):paragraphs;
    const letters=textAnimationUnits(lines,signal);
    if(letters.length)return {targets:letters,byParagraph:false,interval:effect.textIntervalMs};
  }
  const byParagraph = effect.paragraphBuild === 'p' && effect.presetClass === 'entr';
  const targets = typeof effect.paragraphStart === 'number'
    ? paragraphs.slice(effect.paragraphStart, numeric(effect.paragraphEnd ?? effect.paragraphStart) + 1)
    : byParagraph ? paragraphs : [node];
  return { targets, byParagraph, interval:0 };
}

export function slideAnimationTimeline(effects: Fields[], length: (effect: Fields) => number = slideEffectDuration) {
  return pptxEffectTimeline(effects,length);
}

export function playSlideEffect(node: HTMLElement, surface: HTMLElement, effect: Fields, delay: number,
  reducedMotion: boolean, mode: 'show' | 'preview' | 'sequence' = 'show'): Animation[] {
  if (!Number.isFinite(delay) || delay > 2_147_483_647) return [];
  const duration = reducedMotion ? 1 : Math.max(1, numeric(effect.durationMs));
  const iterations = effect.repeatCount === 'indefinite' && mode === 'show' ? Infinity : Math.max(1, numeric(effect.repeatTimes));
  const options: KeyframeAnimationOptions = {
    duration, delay, iterations: iterations * (effect.autoReverse === true ? 2 : 1),
    direction: effect.autoReverse === true ? 'alternate' : 'normal',
    easing: reducedMotion ? 'linear' : animationEasing(effect), fill: mode === 'preview' && typeof effect.textIntervalMs!=='number' ? 'none' : 'forwards',
  };
  // Preserve the authored interval in the show without claiming that a
  // missing color has been painted, or enabling the unsupported preview.
  if (mode === 'show' && effect.timingOnly === true && !effect.color) return [node.animate([{}, {}], options)];
  const preset=stringValue(effect.preset);
  const entry=pptxEffectPreset(preset);
  if (effect.presetClass === 'entr' || effect.presetClass === 'exit') {
    const entrance = effect.presetClass === 'entr';
    if(preset==='count-up'&&!reducedMotion){
      const counter=animateCounter(node,options);
      if(counter)return [counter];
    }
    const reveal = entranceClip(preset.replace(/-out$/u,''))??revealEffect(preset);
    let frames:Keyframe[];
    if (reveal&&!reducedMotion) frames=entrance?reveal:[...reveal].reverse();
    else if (entry?.tracks&&!reducedMotion)frames=effectFrames(node,surface,entry.tracks);
    else if (['fly-in','crawl-in','fly-out','crawl-out'].includes(preset) && !reducedMotion) {
      const stage = surface.getBoundingClientRect();
      const box = node.getBoundingClientRect();
      const scale = stage.height / surface.offsetHeight || 1;
      const flags=Number(effect.presetSubtype);
      const from=[1,2,3,4,6,8,9,12].includes(flags)?flags:4;
      const dy=(from&1?stage.top-box.bottom:from&4?stage.bottom-box.top:0)/scale;
      const dx=(from&8?stage.left-box.right:from&2?stage.right-box.left:0)/scale;
      frames=[{ translate: dx+'px ' + dy + 'px' }, { translate: '0 0' }];
      if(!entrance)frames.reverse();
    }else{
      const fade=!reducedMotion&&entry?.presetId===10;
      frames=entrance?[{opacity:fade?0:1},{opacity:1}]:[{opacity:1},{opacity:0}];
      if(!fade)options.easing=entrance?'step-start':'step-end';
    }
    // Hold the last exit frame outside hit testing. A later entrance on
    // the same object restores visibility without changing its edit state.
    frames=frames.map((frame,i)=>({
      opacity:1,...frame,visibility:!entrance&&i===frames.length-1?'hidden':'visible',
    }));
    return [node.animate(frames,options)];
  }
  if (effect.presetClass === 'emph'&&entry) return emphasize(node,surface,entry,stringValue(effect.color),options);
  if (effect.presetClass === 'path') {
    const keyframes = motionFrames(surface, node, effect);
    if (keyframes.length) return [node.animate(keyframes, options)];
  }
  return [];
}

type PreparePreviewMedia = (shape: Fields, signal: AbortSignal) => Promise<{ media: HTMLMediaElement; src: string }>;
type BookmarkPreviewCue = { timeMs: number; play: () => Promise<unknown> };

async function playBookmarkPreview(frame: HTMLElement, shape: Fields, cues: BookmarkPreviewCue[], sequence: boolean,
  signal: AbortSignal, prepareMedia: PreparePreviewMedia): Promise<void> {
  if (signal.aborted) return;
  const controller = new AbortController();
  const lifetime = AbortSignal.any([signal, controller.signal]);
  try {
    const { media, src } = await prepareMedia(shape, lifetime);
    lifetime.throwIfAborted();
    const trim = object(shape.mediaTrim);
    const startMs = Math.max(numeric(trim.startMs), sequence ? 0 : itemAt(cues, 0).timeMs - 750);
    const ordinaryPlayer = frame.querySelector<HTMLMediaElement>(':scope > video, :scope > audio');
    const resume = ordinaryPlayer && !ordinaryPlayer.paused;
    if (resume) ordinaryPlayer.pause();
    media.dataset.slidePreviewMedia = '';
    media.setAttribute('aria-hidden', 'true');
    frame.append(media);
    lifetime.addEventListener('abort', () => {
      media.remove();
      if (resume && ordinaryPlayer.isConnected && ordinaryPlayer.hasAttribute('src')) void ordinaryPlayer.play().catch(() => {});
    }, { once: true });
    const playing: Promise<unknown>[] = [];
    await new Promise<void>(finish => {
      const events = { once: true, signal: lifetime };
      let pending = cues.length;
      for (const cue of cues) {
        const watching = new AbortController();
        observeSlideMediaBookmark(media, cue.timeMs, AbortSignal.any([lifetime, watching.signal]), () => {
          watching.abort();
          playing.push(cue.play());
          if (--pending === 0) finish();
        }, { startMs, endMs: numeric(trim.endMs) });
      }
      lifetime.addEventListener('abort', () => finish(), { once: true });
      media.addEventListener('error', () => finish(), events);
      // Pausing suspends the media clock. Only a completed clip, cancellation
      // or a playback failure should dispose the player before a bookmark.
      media.addEventListener('slide-clip-finished', () => finish(), events);
      media.addEventListener('ended', () => finish(), events);
      mountSlideMediaPlayback(media, { startMs, endMs: numeric(trim.endMs), loop: false }, lifetime, finish);
      media.src = src;
      void media.play().catch(finish);
    });
    await Promise.allSettled(playing);
  } finally { controller.abort() }
}

export async function previewSlideAnimations(surface: HTMLElement, effects: Fields[], shapeFields: ReadonlyMap<string, Fields>,
  signal: AbortSignal, sequence: boolean, prepareMedia: PreparePreviewMedia): Promise<void> {
  if (signal.aborted) return;
  const reducedMotion = matchMedia('(prefers-reduced-motion: reduce)').matches;
  const targets = new Map<Fields, ReturnType<typeof slideAnimationTargets>>();
  const shapes = new Map([...surface.querySelectorAll<HTMLElement>('[data-slide-shape]')].map(node => [node.dataset.slideShape, node]));
  const bookmarks = new Map<Fields, { frame: HTMLElement; cues: BookmarkPreviewCue[] }>();
  const ordinary: Fields[] = [];
  for (const effect of effects) {
    const node = shapes.get(stringValue(effect.targetShapeId));
    if (!node || !supportedSlideEffect(effect)) continue;
    if (effect.trigger === 'shapeClick' && !shapes.has(stringValue(effect.triggerShapeId))) continue;
    const result = slideAnimationTargets(node, effect,signal);
    if (!result.targets.length) continue;
    if (effect.trigger === 'mediaBookmark') {
      const bookmark = slideAnimationMediaBookmark(effect, shapeFields);
      const frame = bookmark && shapes.get(stringValue(bookmark.shape.id))?.querySelector<HTMLElement>(':scope > .office-slide-media-frame');
      if (!bookmark || !frame) continue;
      let group = bookmarks.get(bookmark.shape);
      if (!group) {
        group = { frame, cues: [] };
        bookmarks.set(bookmark.shape, group);
      }
      group.cues.push({ timeMs: bookmark.timeMs, play: () => play(effect, Math.max(0, numeric(effect.delayMs)), 'sequence') });
    } else ordinary.push(effect);
    targets.set(effect, result);
  }
  const length = (effect: Fields) => Math.max(1, reducedMotion ? 1 : numeric(effect.durationMs))
    * Math.max(1, numeric(effect.repeatTimes)) * (effect.autoReverse === true ? 2 : 1);
  const timing = slideAnimationTimeline(ordinary, effect => {
    const target = targets.get(effect);
    if (!target) return length(effect);
    return length(effect) * (target.byParagraph ? target.targets.length : 1)+target.interval*(target.targets.length-1);
  });
  const groups = new Map<string, number>();
  for (const item of timing) groups.set(item.branch, Math.max(groups.get(item.branch) ?? 0, item.end));
  let offset = 0;
  for (const [key, duration] of groups) {
    groups.set(key, offset);
    offset += duration;
  }
  const baseOpacity = new Map<HTMLElement, string>();
  const first = new Set<HTMLElement>();
  const animations = new Set<Animation>();
  signal.addEventListener('abort', () => {
    for (const animation of animations) animation.cancel();
    for (const [target, value] of baseOpacity) target.style.opacity = value;
  }, { once: true });
  function play(effect: Fields, start: number, mode: 'sequence' | 'preview'): Promise<unknown> {
    if (signal.aborted) return Promise.resolve();
    const target = targets.get(effect);
    if (!target) return Promise.resolve();
    const { targets: nodes, byParagraph, interval } = target;
    const active = nodes.flatMap((target, paragraph) => playSlideEffect(target, surface, effect,
      start + paragraph * (byParagraph ? length(effect) : interval), reducedMotion, mode));
    for (const animation of active) animations.add(animation);
    return Promise.allSettled(active.map(animation => animation.finished));
  }
  for (const [effect, { targets: nodes }] of targets) {
    if ((!sequence && effect.trigger !== 'mediaBookmark' && typeof effect.textIntervalMs!=='number') || !['entr', 'exit'].includes(stringValue(effect.presetClass))) continue;
    for (const target of nodes) {
      if (!first.has(target) && effect.presetClass === 'entr') {
        baseOpacity.set(target, target.style.opacity);
        target.style.opacity = '0';
      }
      first.add(target);
    }
  }
  await Promise.all(ordinary.map((effect, index) => {
    const item = itemAt(timing, index);
    const start = sequence ? (groups.get(item.branch) ?? 0) + item.start : 0;
    return play(effect, start, sequence ? 'sequence' : 'preview');
  }));
  for (const [shape, { frame, cues }] of bookmarks) {
    await playBookmarkPreview(frame, shape, cues, sequence, signal, prepareMedia);
  }
}

function animationEasing(effect: Fields): string {
  const accelerate = Math.max(0, Math.min(1, numeric(effect.accelerate) / 100));
  const decelerate = Math.max(0, Math.min(1, numeric(effect.decelerate) / 100));
  // The preset is a UI hint. Only the behavior's bounceEnd changes the clock.
  // Sample a damped spring over the requested tail, joining the regular
  // motion continuously in both position and velocity at the boundary.
  const tail=numeric(effect.bounceEnd)/100;
  if (tail>0 && tail<=1) {
    const start=1-tail;
    const velocity=1/(1-accelerate/2);
    const boundary=1-velocity*tail;
    const pos=(t:number)=>t<accelerate?velocity*t*t/(2*accelerate):velocity*(t-accelerate/2);
    const samples:string[]=[];
    const add=(x:number,t:number)=>samples.push(Number(x.toFixed(7))+' '+Number((100*t).toFixed(7))+'%');
    if (start>0) {
      add(0,0);
      if(accelerate>0) for(let i=1;i<16;i++){
        const t=Math.min(start,accelerate)*i/16;
        add(pos(t),t);
      }
    }
    const at=accelerate<=start?boundary:pos(start);
    const speed=accelerate<=start?velocity:velocity*start/accelerate;
    const decay=4.6+decelerate*2, frequency=3.5*Math.PI;
    for(let i=0;i<64;i++){
      const u=i/64;
      const delta=(1-at)*Math.cos(frequency*u)+((1-at)*decay-speed*tail)/frequency*Math.sin(frequency*u);
      add(1-Math.exp(-decay*u)*delta,start+u*tail);
    }
    add(1,1);
    return 'linear('+samples.join(', ')+')';
  }
  return accelerate || decelerate ? `cubic-bezier(${accelerate},0,${1 - decelerate},1)` : 'linear';
}

function motionFrames(surface: HTMLElement, node: HTMLElement, effect: Fields): Keyframe[] {
  const segments = parseMotionPath(stringValue(effect.motionPath));
  if (!segments) return [];
  const rawPath = segments.map(({command, points}) =>
    [command, ...points.flatMap(point=>[point.x, point.y])].join(' ')).join(' ');
  const { translate } = motionAxes(surface, node, motionSettings(effect.motionOrigin, effect.motionAngle));
  const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', rawPath);
  const length = path.getTotalLength();
  if (!Number.isFinite(length) || length <= 0) return [];
  // CSS translations are in the unscaled surface coordinate system.
  const rect = { width: surface.offsetWidth, height: surface.offsetHeight };
  // Multiple open subpaths move discontinuously between end and start.
  // Interpolating that gap would sweep a returning carousel picture across the page.
  if (/^M\s/u.test(rawPath) && /M/u.test(rawPath.slice(1)) && !/[CcZzml]/u.test(rawPath)) {
    const points=[...rawPath.matchAll(/([ML])\s+([+.\d-]+)\s+([+.\d-]+)/gu)]
      .map(([,op,x,y])=>({move:op==='M',x:Number(x)*rect.width,y:Number(y)*rect.height}));
    if(points.length>1 && points.length<=2048 && points.every(p=>Number.isFinite(p.x) && Number.isFinite(p.y))) {
      let total=0;
      const progress=points.map((p,i)=>{
        if(i && !p.move)total+=Math.hypot(p.x-itemAt(points, i-1).x,p.y-itemAt(points, i-1).y);
        return total;
      });
      if(total>0)return points.map((p,i)=>({translate:translate(p),offset:itemAt(progress, i)/total}));
    }
  }
  // Preserve every turn of the authored polyline. Sampling only a fixed
  // number of points can cut across short corners and reverse intersections.
  if (/^M\s/u.test(rawPath) && !/[Cc]|[mMl]/u.test(rawPath.slice(1))) {
    const coords=rawPath.replace(/\s*Z$/iu,'').split(/[ML]/iu).slice(1).map(part=>part.trim().split(/\s+/u).map(Number));
    if(coords.length>1 && coords.length<=2048 && coords.every(pair=>pair.length===2&&pair.every(Number.isFinite))) {
      const points = coords.map(pair => ({ x: itemAt(pair, 0) * rect.width, y: itemAt(pair, 1) * rect.height }));
      if(/Z$/iu.test(rawPath))points.push(itemAt(points, 0));
      const distances=points.map((point,i)=>i?Math.hypot(point.x-itemAt(points, i-1).x,point.y-itemAt(points, i-1).y):0);
      const total=distances.reduce((sum,step)=>sum+step,0);
      if(!(total>0))return [];
      const frames:Keyframe[]=[];
      let progress=0;
      for(const [i,to] of points.entries()) {
        const from=points[i-1]??to;
        const step=itemAt(distances, i);
        const count=i?Math.ceil(30*step/total):1;
        for(let j=1;j<=count;j++) {
          const f=j/count;
          const tx=from.x+(to.x-from.x)*f,ty=from.y+(to.y-from.y)*f;
          frames.push({translate:translate({x:tx,y:ty}),offset:Math.min(1,(progress+step*f)/total)});
        }
        progress+=step;
      }
      return frames;
    }
  }
  return Array.from({ length: 31 }, (_, index) => {
    const point = path.getPointAtLength(index * length / 30);
    return { translate:translate({x:point.x*rect.width,y:point.y*rect.height}) };
  });
}
