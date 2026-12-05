import { numeric, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

const playing = new WeakMap<HTMLElement, Animation>();
const speedDuration: Record<string, number> = { fast: 250, med: 500, slow: 1_000 };
const supportedTransitions = new Set(['none', 'cut', 'fade', 'push', 'cover', 'pull', 'wipe', 'split', 'zoom']);

export function playSlideTransition(surface: HTMLElement, authored: Fields, fallback: Fields = {}): void {
  playing.get(surface)?.cancel();
  const transition = !supportedTransitions.has(stringValue(authored.type)) && fallback.type ? fallback : authored;
  const type = stringValue(transition.type);
  if (!type || type === 'none' || (type === 'cut' && transition.throughBlack !== true)
      || window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const duration = transition.durationMs === undefined
    ? speedDuration[stringValue(transition.speed)] ?? speedDuration.fast!
    : Math.max(0, numeric(transition.durationMs));
  if (duration === 0) return;
  const direction = stringValue(transition.direction) || 'l';
  const x = direction.includes('l') ? '100%' : direction.includes('r') ? '-100%' : '0';
  const y = direction.includes('u') ? '100%' : direction.includes('d') ? '-100%' : '0';
  const frame = transitionStart(type, direction, x, y, transition);
  playing.set(surface, surface.animate(frame, { duration, easing: transition.throughBlack ? 'linear' : 'ease-out' }));
}

function transitionStart(type: string, direction: string, x: string, y: string, transition: Fields): Keyframe[] {
  if ((type === 'fade' || type === 'cut') && transition.throughBlack === true) {
    const black = { filter: 'brightness(0)', offset: 0.5 };
    return type === 'fade'
      ? [{ filter: 'brightness(1)' }, black, { filter: 'brightness(1)' }]
      : [{ filter: 'brightness(1)', easing: 'steps(1,end)' }, { ...black, easing: 'steps(1,end)' },
        { filter: 'brightness(1)', offset: 0.7 }, { filter: 'brightness(1)' }];
  }
  if (type === 'push' || type === 'cover' || type === 'pull') {
    return [{ translate: x + ' ' + y }, { translate: '0 0' }];
  }
  if (type === 'wipe') {
    const cover = ({ l: '0 0 0 100%', r: '0 100% 0 0', u: '100% 0 0 0', d: '0 0 100% 0' })[direction] ?? '0 0 0 100%';
    return [{ clipPath: 'inset(' + cover + ')' }, { clipPath: 'inset(0)' }];
  }
  if (type === 'split') {
    const vertical = transition.orientation === 'vert';
    const cover = vertical ? '0 50%' : '50% 0';
    return [{ clipPath: 'inset(' + cover + ')' }, { clipPath: 'inset(0)' }];
  }
  if (type === 'zoom') {
    return [{ scale: direction === 'out' ? 1.4 : .6, opacity: 0 }, { scale: 1, opacity: 1 }];
  }
  return [{ opacity: 0 }, { opacity: 1 }];
}
