import { pptxTransitionDuration, pptxTransitionPlayback } from '@mokrew/document/drawing/pptx-transition';
import { numeric, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

const playing = new WeakMap<HTMLElement, () => void>();
export function previewPullUsesPreviousSlide(authored: Fields, fallback: Fields): boolean {
  return pptxTransitionPlayback(authored, fallback).type === 'pull';
}

export function playSlideTransition(surface: HTMLElement, authored: Fields, fallback: Fields = {},
  previous?: { surface?: HTMLElement; source?: Fields[]; destination?: Fields[]; preview?: boolean; finished?: () => void }): (() => void) | undefined {
  playing.get(surface)?.();
  const plan = pptxTransitionPlayback(authored, fallback, previous?.destination, previous?.source);
  const transition = plan.transition;
  const type = stringValue(transition.type);
  if (!type || type === 'none' || (type === 'cut' && transition.throughBlack !== true)
      || window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const duration = pptxTransitionDuration(transition);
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
  const objects: Animation[] = [];
  surface.dataset.transitionPlayback = plan.mode;
  if (plan.mode === 'object') {
    const targets = new Map<string, HTMLElement>();
    for (const node of surface.querySelectorAll<HTMLElement>('[data-presentation-shape],[data-slide-text-object]')) {
      const id = node.dataset.presentationShape ?? node.dataset.slideTextObject?.match(/^slide:(.+)$/u)?.[1];
      if (id) targets.set(id, node);
    }
    for (const { to, translate, scale } of plan.matches) {
      const node = targets.get(to);
      if (!node) continue;
      objects.push(node.animate([{ translate, scale }, { translate: '0 0', scale: '1 1' }], { duration, easing: 'ease-out' }));
    }
  }
  const cleanup = () => {
    if (playing.get(surface) !== cleanup) return;
    playing.delete(surface);
    animation.cancel();
    for (const object of objects) object.cancel();
    delete surface.dataset.transitionPlayback;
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

export function transitionStart(type: string, direction: string, x: number, y: number, transition: Fields): Keyframe[] {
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
  if (type === 'blinds' || type === 'comb') {
    const vertical = direction === 'vert';
    const bars = (open: number) => {
      const points = ['0 0'];
      const point = (u: number, v: number) => vertical ? v + '% ' + u + '%' : u + '% ' + v + '%';
      for (let i = 0; i < 10; i++) {
        const a = i * 10, b = a + 10;
        const x0 = type === 'comb' && i % 2 ? 100 - open : 0;
        const x1 = type === 'comb' ? x0 + open : 100;
        const bottom = type === 'comb' ? b : a + open / 10;
        points.push(point(x0, a), point(x1, a), point(x1, bottom), point(x0, bottom), point(x0, a), '0 0');
      }
      return 'polygon(evenodd, ' + points.join(', ') + ')';
    };
    return [{ clipPath: bars(0) }, { clipPath: bars(100) }];
  }
  if (type === 'newsflash') return [
    { rotate: '-720deg', scale: .02, opacity: 0 }, { rotate: '-360deg', scale: .45, opacity: 1, offset: .5 },
    { rotate: '0deg', scale: 1, opacity: 1 },
  ];
  if (type === 'dissolve') return dissolveMasks();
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

// Reuse a small deterministic mask sequence for the gallery, slide preview and show.
let dissolveFrames: Keyframe[] | undefined;
function dissolveMasks(): Keyframe[] {
  if (dissolveFrames) return dissolveFrames;
  const canvas = document.createElement('canvas');
  canvas.width = 160;
  canvas.height = 90;
  const context = canvas.getContext('2d');
  if (!context) return [{ opacity: 0 }, { opacity: 1 }];
  const noise = new Uint8Array(canvas.width * canvas.height);
  let seed = 197;
  for (let index = 0; index < noise.length; index++) {
    seed = (Math.imul(1664525, seed) + 1013904223) >>> 0;
    noise[index] = seed >>> 24;
  }
  dissolveFrames = Array.from({ length: 17 }, (_, step) => {
    for (let i = 0; i < noise.length; i++) {
      if ((noise[i]! >> 4) === step - 1) context.fillRect(i % canvas.width, Math.floor(i / canvas.width), 1, 1);
    }
    return { maskImage: 'url("' + canvas.toDataURL() + '")', maskSize: '100% 100%' };
  });
  return dissolveFrames;
}
