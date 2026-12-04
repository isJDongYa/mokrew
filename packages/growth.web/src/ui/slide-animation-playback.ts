import { numeric, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

export function slideEffectDuration(effect: Fields): number {
  const repeat = effect.repeatCount === 'indefinite' ? Infinity : Math.max(1, numeric(effect.repeatTimes));
  return Math.max(1, numeric(effect.durationMs)) * repeat * (effect.autoReverse === true ? 2 : 1);
}

export function supportedSlideEffect(effect: Fields): boolean {
  return ['entr', 'exit'].includes(stringValue(effect.presetClass))
    || effect.presetClass === 'emph' && /^#[0-9a-f]{6}$/iu.test(stringValue(effect.color))
    || effect.presetClass === 'path' && Boolean(effect.motionPath);
}

export function playSlideEffect(node: HTMLElement, surface: HTMLElement, effect: Fields, delay: number,
  reducedMotion: boolean, forPreview = false): Animation[] {
  if (!Number.isFinite(delay) || delay > 2_147_483_647) return [];
  const duration = reducedMotion ? 1 : Math.max(1, numeric(effect.durationMs));
  const iterations = effect.repeatCount === 'indefinite' && !forPreview ? Infinity : Math.max(1, numeric(effect.repeatTimes));
  const options: KeyframeAnimationOptions = {
    duration, delay, iterations: iterations * (effect.autoReverse === true ? 2 : 1),
    direction: effect.autoReverse === true ? 'alternate' : 'normal',
    easing: animationEasing(effect), fill: forPreview ? 'none' : 'forwards',
  };
  if (effect.presetClass === 'entr' || effect.presetClass === 'exit') {
    const entrance = effect.presetClass === 'entr';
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
