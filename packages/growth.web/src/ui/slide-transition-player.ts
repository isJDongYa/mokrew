import { numeric, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

const playing = new WeakMap<HTMLElement, () => void>();
const speedDuration: Record<string, number> = { fast: 250, med: 500, slow: 1_000 };
const supportedTransitions = new Set(['none', 'cut', 'fade', 'push', 'cover', 'pull', 'wipe', 'split', 'wheel', 'zoom']);

function activeTransition(authored: Fields, fallback: Fields): Fields {
  return !supportedTransitions.has(stringValue(authored.type)) && fallback.type ? fallback : authored;
}

export function previewPullUsesPreviousSlide(authored: Fields, fallback: Fields): boolean {
  return activeTransition(authored, fallback).type === 'pull';
}

export function playSlideTransition(surface: HTMLElement, authored: Fields, fallback: Fields = {},
  previous?: { surface?: HTMLElement; preview?: boolean; finished?: () => void }): (() => void) | undefined {
  playing.get(surface)?.();
  const transition = activeTransition(authored, fallback);
  const type = stringValue(transition.type);
  if (!type || type === 'none' || (type === 'cut' && transition.throughBlack !== true)
      || window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const duration = transition.durationMs === undefined
    ? speedDuration[stringValue(transition.speed)] ?? speedDuration.fast!
    : Math.max(0, numeric(transition.durationMs));
  if (duration === 0) return;
  const direction = stringValue(transition.direction) || 'l';
  const x = direction.includes('l') ? -100 : direction.includes('r') ? 100 : 0;
  const y = direction.includes('u') ? -100 : direction.includes('d') ? 100 : 0;
  const outgoing = type === 'pull' || previous?.surface
    ? mountOutgoingSlide(surface, previous?.surface, type === 'pull', previous?.preview)
    : undefined;
  const target = type === 'pull' && outgoing ? outgoing : surface;
  const spokes = transition.spokes === undefined ? 4 : numeric(transition.spokes);
  const sweep = type === 'wheel' && spokes > 0 ? 360 / spokes + 'deg' : undefined;
  const frame = sweep
    ? [{ '--ooxml-slide-wheel-reveal': '0deg' }, { '--ooxml-slide-wheel-reveal': sweep }]
    : transitionStart(type, direction, x, y, transition);
  if (sweep) {
    surface.style.setProperty('--ooxml-slide-wheel-step', sweep);
    surface.classList.add('office-slide-transition-wheel');
  }
  const animation = target.animate(frame, { duration, easing: transition.throughBlack ? 'linear' : 'ease-out' });
  const cleanup = () => {
    if (playing.get(surface) !== cleanup) return;
    playing.delete(surface);
    animation.cancel();
    outgoing?.remove();
    if (sweep) {
      surface.classList.remove('office-slide-transition-wheel');
      surface.style.removeProperty('--ooxml-slide-wheel-step');
    }
    previous?.finished?.();
  };
  playing.set(surface, cleanup);
  animation.addEventListener('finish', cleanup, { once: true });
  animation.addEventListener('cancel', cleanup, { once: true });
  return cleanup;
}

function mountOutgoingSlide(surface: HTMLElement, previous: HTMLElement | undefined, above: boolean, preview = false): HTMLElement {
  const layer = surface.ownerDocument.createElement('div');
  layer.className = 'office-slide-transition-layer';
  layer.dataset.slideTransitionOutgoing = above ? 'above' : 'below';
  layer.setAttribute('aria-hidden', 'true');
  layer.inert = true;
  if (previous) layer.append(previous);
  if (preview) {
    layer.classList.add('office-slide-transition-preview');
    surface.append(layer);
  } else surface.after(layer);
  return layer;
}

function transitionStart(type: string, direction: string, x: number, y: number, transition: Fields): Keyframe[] {
  if ((type === 'fade' || type === 'cut') && transition.throughBlack === true) {
    const black = { filter: 'brightness(0)', offset: 0.5 };
    return type === 'fade'
      ? [{ filter: 'brightness(1)' }, black, { filter: 'brightness(1)' }]
      : [{ filter: 'brightness(1)', easing: 'steps(1,end)' }, { ...black, easing: 'steps(1,end)' },
        { filter: 'brightness(1)', offset: 0.7 }, { filter: 'brightness(1)' }];
  }
  if (type === 'push' || type === 'cover') {
    return [{ translate: `${-x}% ${-y}%` }, { translate: '0 0' }];
  }
  if (type === 'pull') {
    return [{ translate: '0 0' }, { translate: `${x}% ${y}%` }];
  }
  if (type === 'wipe') {
    const cover = ({ l: '0 0 0 100%', r: '0 100% 0 0', u: '100% 0 0 0', d: '0 0 100% 0' })[direction] ?? '0 0 0 100%';
    return [{ clipPath: 'inset(' + cover + ')' }, { clipPath: 'inset(0)' }];
  }
  if (type === 'split') {
    const vertical = transition.orientation === 'vert';
    if (direction === 'in') {
      return [{ clipPath: inwardSplit(vertical, 0) }, { clipPath: inwardSplit(vertical, 50) }];
    }
    const cover = vertical ? '0 50%' : '50% 0';
    return [{ clipPath: 'inset(' + cover + ')' }, { clipPath: 'inset(0)' }];
  }
  if (type === 'zoom') {
    return [{ scale: direction === 'out' ? 1.4 : .6, opacity: 0 }, { scale: 1, opacity: 1 }];
  }
  return [{ opacity: 0 }, { opacity: 1 }];
}

function inwardSplit(vertical: boolean, reveal: number): string {
  const start = reveal + '%';
  const end = (100 - reveal) + '%';
  return vertical
    ? `polygon(evenodd, 0 0, ${start} 0, ${start} 100%, 0 100%, 0 0, 100% 0, 100% 100%, ${end} 100%, ${end} 0, 100% 0)`
    : `polygon(evenodd, 0 0, 100% 0, 100% ${start}, 0 ${start}, 0 0, 0 100%, 100% 100%, 100% ${end}, 0 ${end}, 0 100%)`;
}
