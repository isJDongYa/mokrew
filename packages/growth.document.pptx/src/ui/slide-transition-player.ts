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
import { pptxTransitionDuration, pptxTransitionPlayback, type PptxTextMatch } from '@mokrew/pptx-shared/pptx-transition';
import { itemAt, numeric, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const playing = new WeakMap<HTMLElement, () => void>();
export function previewUsesPreviousSlide(authored: Fields, fallback: Fields): boolean {
  const type = pptxTransitionPlayback(authored, fallback).type;
  return type !== 'none' && (type !== 'cut' || authored.throughBlack === true);
}

export function playSlideTransition(surface: HTMLElement, authored: Fields, fallback: Fields = {},
  previous?: { surface?: HTMLElement; source?: Fields[]; destination?: Fields[]; preview?: boolean; finished?: () => void }): (() => void) | undefined {
  playing.get(surface)?.();
  const plan = pptxTransitionPlayback(authored, fallback, previous?.destination, previous?.source);
  const transition = plan.transition;
  const requested = stringValue(transition.type);
  const randomChoices = ['wipe', 'blinds', 'wheel', 'comb', 'checker', 'wedge', 'randomBar'];
  const type = requested === 'random' ? itemAt(randomChoices, Math.floor(Math.random() * randomChoices.length)) : requested;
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
  if (outgoing && (type === 'prism' || type === 'push')) {
    const frames = type === 'prism' ? prismFrames(x,y,transition.isInverted === true,true)
      : [{ translate: '0 0' }, { translate: x + '% ' + y + '%' }];
    objects.push(outgoing.animate(frames, { duration, easing: 'ease-out' }));
  }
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
  const restoreText = previous?.surface && (plan.mode === 'word' || plan.mode === 'character')
    ? animateTextMatches(previous.surface, surface, plan.matches, duration, objects) : undefined;
  const cleanup = () => {
    if (playing.get(surface) !== cleanup) return;
    playing.delete(surface);
    animation.cancel();
    for (const object of objects) object.cancel();
    restoreText?.();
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

// The AST supplies the pairings. Measure the laid-out glyphs of each run,
// skipping fields, composed math and anything with a different rendered value.
function animateTextMatches(source: HTMLElement, target: HTMLElement, matches: PptxTextMatch[],
  duration: number, animations: Animation[]): () => void {
  const index = (surface: HTMLElement) => {
    const result = new Map<string, { node: Text; start: number; end: number }[]>();
    for (const shape of surface.querySelectorAll<HTMLElement>('[data-presentation-shape],[data-slide-text-object]')) {
      if (shape.closest('.slide-surface') !== surface || shape.querySelector('[data-slide-inline-editor]')) continue;
      const id = shape.dataset.presentationShape ?? shape.dataset.slideTextObject?.match(/^slide:(.+)$/u)?.[1];
      if (!id) continue;
      const runs: { node: Text; start: number; end: number }[] = [];
      let start = 0;
      for (const line of shape.querySelectorAll('.slide-text-paragraph')) {
        for (const segment of line.children) {
          if (segment.matches('.slide-paragraph-marker')) continue;
          const end = start + (segment.textContent?.length ?? 0);
          if (segment.firstChild instanceof Text && !segment.firstChild.nextSibling && !segment.hasAttribute('data-slide-field')) {
            runs.push({ node:segment.firstChild, start, end });
          }
          start = end;
        }
        start++;
      }
      result.set(id,runs);
    }
    return result;
  };
  const before = index(source), after = index(target);
  const groups = new Map<Text, { start:number; end:number; origin:DOMRect }[]>();
  for (const { from,to,sourceStart,targetStart,length } of matches) {
    const a = before.get(from)?.find(run => sourceStart >= run.start && sourceStart+length <= run.end);
    const b = after.get(to)?.find(run => targetStart >= run.start && targetStart+length <= run.end);
    if (!a || !b) continue;
    const start = targetStart - b.start, end = start + length, sourceOffset = sourceStart - a.start;
    if (b.node.data.slice(start,end) !== a.node.data.slice(sourceOffset,sourceOffset+length)) continue;
    const range = source.ownerDocument.createRange();
    range.setStart(a.node,sourceOffset);
    range.setEnd(a.node,sourceOffset+length);
    const origin = range.getBoundingClientRect();
    if (!origin.width || !origin.height) continue;
    const group = groups.get(b.node) ?? [];
    group.push({start,end,origin});
    groups.set(b.node,group);
  }
  const restore: (() => void)[] = [];
  const tokens: { span:HTMLElement; origin:DOMRect }[] = [];
  for (const [node,parts] of groups) {
    const layer = target.ownerDocument.createElement('span');
    layer.style.display = 'contents';
    let cursor = 0;
    for (const {start,end,origin} of parts) {
      if (start > cursor) layer.append(node.data.slice(cursor,start));
      const span = target.ownerDocument.createElement('span');
      span.dataset.morphToken = String(start);
      span.textContent = node.data.slice(start,end);
      span.style.display = 'inline-block';
      span.style.lineHeight = '1';
      layer.append(span);
      tokens.push({span,origin});
      cursor = end;
    }
    if (cursor < node.length) layer.append(node.data.slice(cursor));
    node.replaceWith(layer);
    restore.push(() => layer.replaceWith(node));
  }
  // Read geometry together before starting the animations. Percentage offsets
  // also work when the presentation view is scaled to fit its window.
  const bounds = tokens.map(({span}) => span.getBoundingClientRect());
  tokens.forEach(({span,origin:a}, i) => {
    const b = itemAt(bounds, i);
    if (!b.width || !b.height) return;
    const x = (a.x + (a.width-b.width)/2 - b.x)*100/b.width;
    const y = (a.y + (a.height-b.height)/2 - b.y)*100/b.height;
    animations.push(span.animate([{ translate:x+'% '+y+'%', scale:a.width/b.width+' '+a.height/b.height },
      { translate:'0 0', scale:'1 1' }],{duration,easing:'ease-out'}));
  });
  return () => restore.forEach(action => action());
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
    const workspace = surface.parentElement;
    if (!above && workspace?.classList.contains('office-slide-workspace')) {
      // Anchor the outgoing scene in the workspace so it is not itself
      // rotated, translated or clipped by the incoming page's keyframes.
      surface.before(layer);
      Object.assign(layer.style, { inset:'auto', top:surface.offsetTop+'px', left:surface.offsetLeft+'px',
        width:surface.offsetWidth+'px', height:surface.offsetHeight+'px' });
    } else surface.append(layer);
  } else surface.after(layer);
  return layer;
}


// Each keyframe contains the same number of vertices. Chromium can interpolate
// the clipping region without rasterizing either slide or its editable text.
function tiledReveal(type: string, direction: string, progress: number): string {
  const vertical = direction === 'vert';
  const point = (x: number, y: number) => vertical ? y + '% ' + x + '%' : x + '% ' + y + '%';
  const points = ['0 0'];
  const rows = type === 'checker' ? 8 : 32;
  const columns = type === 'checker' ? 10 : 1;
  for (let row = 0; row < rows; row++) {
    for (let column = 0; column < columns; column++) {
      const offset = type === 'checker' ? (row + column) % 2 * .3 : row * 17 % rows / rows * .74;
      const amount = Math.max(0, Math.min(1, (progress - offset) / (1 - offset)));
      const x = column * 100 / columns, y = row * 100 / rows;
      const right = x + amount * 100 / columns, bottom = (row + 1) * 100 / rows;
      points.push(point(x,y), point(right,y), point(right,bottom), point(x,bottom), point(x,y), '0 0');
    }
  }
  return 'polygon(evenodd, ' + points.join(', ') + ')';
}

function shapeReveal(type: string, progress: number): string {
  const polygon = (points: readonly [number, number][]) =>
    'polygon(' + points.map(([x,y]) => (50 + x * progress) + '% ' + (50 + y * progress) + '%').join(', ') + ')';
  if (type === 'circle') return 'circle(' + 72 * progress + '% at center)';
  if (type === 'diamond') return polygon([[0,-100],[100,0],[0,100],[-100,0]]);
  if (type === 'plus') return polygon([[-50,-90],[50,-90],[50,-50],[90,-50],[90,50],[50,50],
    [50,90],[-50,90],[-50,50],[-90,50],[-90,-50],[-50,-50]]);
  const points = ['50% 50%'];
  for (let i = -24; i <= 24; i++) {
    const angle = i * Math.PI / 24 * progress;
    points.push((50 + 75 * Math.sin(angle)) + '% ' + (50 - 75 * Math.cos(angle)) + '%');
  }
  return 'polygon(' + points.join(', ') + ')';
}

function prismFrames(x: number, y: number, inner: boolean, outgoing: boolean): Keyframe[] {
  const axis = x ? 'Y' : 'X';
  const sign = Math.sign(x || -y) * (inner ? -1 : 1);
  const edge = x ? (x < 0 ? 'left' : 'right') : (y < 0 ? 'top' : 'bottom');
  const opposite = x ? (x < 0 ? 'right' : 'left') : (y < 0 ? 'bottom' : 'top');
  const transformOrigin = outgoing ? opposite : edge;
  return Array.from({ length: 13 }, (_, i) => {
    const phase = i / 12, position = outgoing ? phase : phase - 1;
    const depth = Math.sin(phase * Math.PI);
    return {
      transformOrigin, transform: 'perspective(1800px) translate3d(' + x * position + '%, ' + y * position +
        '%, 0) scale(' + (1 - .17 * depth) + ') rotate' + axis + '(' + sign * position * 90 + 'deg)',
      filter: 'brightness(' + (1 - .34 * Math.abs(position)) + ')',
    };
  });
}

export function transitionStart(type: string, direction: string, x: number, y: number, transition: Fields): Keyframe[] {
  if ((type === 'fade' || type === 'cut') && transition.throughBlack === true) {
    const black = { filter: 'brightness(0)', offset: 0.5 };
    return type === 'fade'
      ? [{ filter: 'brightness(1)' }, black, { filter: 'brightness(1)' }]
      : [{ filter: 'brightness(1)', easing: 'steps(1,end)' }, { ...black, easing: 'steps(1,end)' },
        { filter: 'brightness(1)', offset: 0.7 }, { filter: 'brightness(1)' }];
  }
  if (type === 'randomBar' || type === 'checker') {
    return Array.from({ length: 13 }, (_, i) => ({ clipPath: tiledReveal(type, direction, i/12) }));
  }
  if (['circle', 'diamond', 'plus', 'wedge'].includes(type)) {
    return Array.from({ length: type === 'wedge' ? 25 : 2 }, (_, i) => ({
      clipPath: shapeReveal(type, type === 'wedge' ? i/24 : i),
    }));
  }
  if (type === 'strips') {
    return Array.from({ length: 17 }, (_, i) => {
      const point = (a:number,b:number) => (x < 0 ? 100-a : a) + '% ' + (y < 0 ? 100-b : b) + '%';
      const points = ['0 0'];
      for (let j = 0; j < 12; j++) {
        const w = Math.min(100, Math.max(0, i * 12.5 - j * 100 / 12));
        const a = j*100/12, b = (j+1)*100/12;
        points.push(point(0,a),point(w,a),point(w,b),point(0,b),point(0,a),'0 0');
      }
      return { clipPath: 'polygon(evenodd, ' + points.join(', ') + ')' };
    });
  }
  if (type === 'prism') return prismFrames(x,y,transition.isInverted === true,false);
  if (type === 'doors') {
    const start = direction === 'vert' ? '0 50%' : '50% 0';
    return [{ clipPath: 'inset(' + start + ')', scale: .72, filter: 'brightness(.45)' },
      { clipPath: 'inset(0 0)', scale: 1, filter: 'brightness(1)' }];
  }
  if (type === 'airplane') {
    const sign = transition.invX ? -1 : 1;
    const nose = sign > 0 ? '100%' : '0%', tail = sign > 0 ? '0%' : '100%';
    return [{ clipPath: 'polygon(' + tail + ' 0, ' + nose + ' 50%, ' + nose + ' 50%, ' + tail + ' 100%)',
      transform: 'translate(' + -sign*100 + '%, 43%) rotate(' + -sign*21 + 'deg) scale(.12)' },
      { clipPath: 'polygon(' + tail + ' 0, ' + nose + ' 40%, ' + nose + ' 60%, ' + tail + ' 100%)',
        transform: 'translate(0,0) rotate(' + -sign*14 + 'deg) scale(.42)', offset: .6 },
      { clipPath: 'polygon(' + tail + ' 0, ' + nose + ' 0, ' + nose + ' 100%, ' + tail + ' 100%)',
        transform: 'translate(0,0) rotate(0deg) scale(1)' }];
  }
  if (type === 'peelOff') {
    return Array.from({ length: 17 }, (_, i) => {
      const p = i/16, point = (x:number,y:number) => (transition.invX ? x : 100-x) + '% ' + y + '%';
      const a = Math.min(100, p * 200), b = Math.max(0, p * 200 - 100);
      return { clipPath: 'polygon(' + [point(0,0),point(a,0),point(a,b),point(b,a),point(0,a)].join(', ') + ')',
        filter: 'brightness(' + (.72 + .28 * p) + ')' };
    });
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
      if ((itemAt(noise, i) >> 4) === step - 1) context.fillRect(i % canvas.width, Math.floor(i / canvas.width), 1, 1);
    }
    return { maskImage: 'url("' + canvas.toDataURL() + '")', maskSize: '100% 100%' };
  });
  return dissolveFrames;
}
