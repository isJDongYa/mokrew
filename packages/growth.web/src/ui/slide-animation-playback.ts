import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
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
}

export function slideEffectDuration(effect: Fields): number {
  const repeat = effect.repeatCount === 'indefinite' ? Infinity : Math.max(1, numeric(effect.repeatTimes));
  return Math.max(1, numeric(effect.durationMs)) * repeat * (effect.autoReverse === true ? 2 : 1);
}

export function supportedSlideEffect(effect: Fields): boolean {
  return ['entr', 'exit'].includes(stringValue(effect.presetClass))
    || effect.presetClass === 'emph' && /^#[0-9a-f]{6}$/iu.test(stringValue(effect.color))
    || effect.presetClass === 'path' && Boolean(effect.motionPath);
}

export function slideAnimationTargets(node: HTMLElement, effect: Fields): { targets: HTMLElement[]; byParagraph: boolean } {
  const paragraphs = [...node.querySelectorAll<HTMLElement>(':scope > .slide-text-box .slide-text-paragraph')];
  const byParagraph = effect.paragraphBuild === 'p' && effect.presetClass === 'entr';
  const targets = typeof effect.paragraphStart === 'number'
    ? paragraphs.slice(effect.paragraphStart, numeric(effect.paragraphEnd ?? effect.paragraphStart) + 1)
    : byParagraph && paragraphs.length ? paragraphs : [node];
  return { targets, byParagraph };
}

export function slideAnimationTimeline(effects: Fields[], length: (effect: Fields) => number = slideEffectDuration) {
  let group = 0;
  let previous = { start: 0, end: 0 };
  const interactive = new Map<string, typeof previous>();
  return effects.map(effect => {
    const delay = Math.max(0, numeric(effect.delayMs));
    const duration = Math.max(0, numeric(effect.durationMs ?? 500));
    const byShape = effect.trigger === 'shapeClick';
    const trigger = stringValue(byShape ? effect.sequenceTrigger : effect.trigger);
    if (!byShape && ['onClick', 'clickEffect'].includes(trigger)) {
      group += 1;
      previous = { start: 0, end: 0 };
    }
    const branch = byShape ? 'trigger:' + stringValue(effect.triggerShapeId) : 'click:' + group;
    const last = byShape ? interactive.get(branch) ?? { start: 0, end: 0 } : previous;
    const offset = trigger === 'afterPrevious' || trigger === 'afterEffect' ? last.end
      : trigger === 'withPrevious' || trigger === 'withEffect' ? last.start : 0;
    const start = (Number.isFinite(offset) ? offset : last.start) + delay;
    const end = start + length(effect);
    if (byShape) interactive.set(branch, { start, end });
    else if (effect.trigger !== 'mediaBookmark') previous = { start, end };
    return { branch, start, end, delay, duration };
  });
}

export function playSlideEffect(node: HTMLElement, surface: HTMLElement, effect: Fields, delay: number,
  reducedMotion: boolean, mode: 'show' | 'preview' | 'sequence' = 'show'): Animation[] {
  if (!Number.isFinite(delay) || delay > 2_147_483_647) return [];
  const duration = reducedMotion ? 1 : Math.max(1, numeric(effect.durationMs));
  const iterations = effect.repeatCount === 'indefinite' && mode === 'show' ? Infinity : Math.max(1, numeric(effect.repeatTimes));
  const options: KeyframeAnimationOptions = {
    duration, delay, iterations: iterations * (effect.autoReverse === true ? 2 : 1),
    direction: effect.autoReverse === true ? 'alternate' : 'normal',
    easing: animationEasing(effect), fill: mode === 'preview' ? 'none' : 'forwards',
  };
  if (effect.presetClass === 'entr' || effect.presetClass === 'exit') {
    const entrance = effect.presetClass === 'entr';
    const reveal = entrance && !reducedMotion && entranceClip(stringValue(effect.preset));
    if (reveal) return [node.animate(reveal.map(frame => ({ ...frame, opacity: 1 })), options)];
    if (entrance && (effect.preset === 'fly-in' || effect.preset === 'crawl-in') && !reducedMotion) {
      const stage = surface.getBoundingClientRect();
      const box = node.getBoundingClientRect();
      const scale = stage.height / surface.offsetHeight || 1;
      const dy = (stage.bottom - box.top) / scale;
      return [node.animate([{ translate: '0 ' + dy + 'px', opacity: 1 }, { translate: '0 0', opacity: 1 }], options)];
    }
    const fade = !reducedMotion && (effect.presetId === 10 || effect.preset === 'fade' || effect.preset === 'fade-out');
    const visible = { opacity: 1 }, hidden = { opacity: 0 };
    return [node.animate(entrance ? [fade ? hidden : visible, visible] : [visible, hidden], {
      ...options, easing: fade ? options.easing : entrance ? 'step-start' : 'step-end',
    })];
  }
  if (effect.presetClass === 'emph') {
    const color = stringValue(effect.color);
    if (!/^#[0-9a-f]{6}$/iu.test(color)) return [];
    const paths = [...node.querySelectorAll<SVGPathElement>(':scope > svg.office-slide-geometry > path')]
      .filter(path => path.style.fill !== 'none');
    if (paths.length) return paths.map(path => path.animate([{ fill: getComputedStyle(path).fill }, { fill: color }], options));
    return [node.animate([{ backgroundColor: getComputedStyle(node).backgroundColor }, { backgroundColor: color }], options)];
  }
  if (effect.presetClass === 'path') {
    const keyframes = motionFrames(surface, stringValue(effect.motionPath));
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
    const startMs = Math.max(numeric(trim.startMs), sequence ? 0 : cues[0]!.timeMs - 750);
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
        });
      }
      lifetime.addEventListener('abort', () => finish(), { once: true });
      media.addEventListener('error', () => finish(), events);
      media.addEventListener('pause', () => finish(), events);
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
    const result = slideAnimationTargets(node, effect);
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
    const target = targets.get(effect)!;
    return length(effect) * (target.byParagraph ? target.targets.length : 1);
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
    const { targets: nodes, byParagraph } = targets.get(effect)!;
    const active = nodes.flatMap((target, paragraph) => playSlideEffect(target, surface, effect,
      start + (byParagraph ? paragraph * length(effect) : 0), reducedMotion, mode));
    for (const animation of active) animations.add(animation);
    return Promise.allSettled(active.map(animation => animation.finished));
  }
  for (const [effect, { targets: nodes }] of targets) {
    if ((!sequence && effect.trigger !== 'mediaBookmark') || !['entr', 'exit'].includes(stringValue(effect.presetClass))) continue;
    for (const target of nodes) {
      if (!first.has(target) && effect.presetClass === 'entr') {
        baseOpacity.set(target, target.style.opacity);
        target.style.opacity = '0';
      }
      first.add(target);
    }
  }
  await Promise.all(ordinary.map((effect, index) => {
    const item = timing[index]!;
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
  return accelerate || decelerate ? `cubic-bezier(${accelerate},0,${1 - decelerate},1)` : 'linear';
}

function motionFrames(surface: HTMLElement, source: string): Keyframe[] {
  if (!/^[MLCZE\d.+\-\s]+$/iu.test(source) || source.length > 24000) return [];
  const rawPath = source.trim().replace(/\bE$/iu, '').trim();
  if (!/^[Mm]/u.test(rawPath)) return [];
  const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', rawPath);
  const length = path.getTotalLength();
  if (!Number.isFinite(length) || length <= 0) return [];
  const rect = surface.getBoundingClientRect();
  return Array.from({ length: 31 }, (_, index) => {
    const point = path.getPointAtLength(index * length / 30);
    return { translate: `${point.x * rect.width}px ${point.y * rect.height}px` };
  });
}
