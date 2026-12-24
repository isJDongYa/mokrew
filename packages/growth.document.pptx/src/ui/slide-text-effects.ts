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
import { drawingInnerShadow, glyphInnerShadow } from './slide-inner-shadow.js';
import { numeric, object, records, solidColor } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const namespace = 'http://www.w3.org/2000/svg';
function vector<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number>) {
  const element = document.createElementNS(namespace, tag);
  for (const [name, value] of Object.entries(attrs)) element.setAttribute(name, String(value));
  return element;
}

function shadow(effect: Fields) {
  const color = solidColor(effect) || '#000000';
  const opacity = 1 - Math.max(0, Math.min(100, numeric(effect.transparency))) / 100;
  const angle = numeric(effect.direction) * Math.PI / 180;
  const distance = effect.type === 'outerShdw' ? numeric(effect.distance) : 0;
  return { color, opacity, x: Math.cos(angle) * distance, y: Math.sin(angle) * distance, radius: numeric(effect.radius) };
}

export function paintSlideTextEffects(node: HTMLElement, style: Fields, points: (value: number) => string) {
  const effects = records(style.textEffects);
  const reflections = effects.find(effect => effect.type === 'reflection');
  const filter = effects.filter(effect => effect.type === 'glow' || effect.type === 'outerShdw').map(effect => {
    const sample = shadow(effect);
    return `drop-shadow(${points(sample.x)} ${points(sample.y)} ${points(sample.radius * .5)} color-mix(in srgb, ${sample.color} ${sample.opacity * 100}%, transparent))`;
  });
  const inner = effects.find(effect=>effect.type==='innerShdw');
  if (inner) filter.unshift(glyphInnerShadow(node,style,inner));
  if (!filter.length && !reflections) return;
  node.style.display = 'inline-block';
  node.dataset.slideTextEffects = effects.map(effect => String(effect.type)).join(' ');
  if (filter.length) node.style.filter = filter.join(' ');
  if (reflections) {
    const start = numeric(reflections.startOpacity) / 100;
    const edge = 100 - numeric(reflections.endPosition);
    node.style.setProperty('-webkit-box-reflect', `below ${points(numeric(reflections.distance))} linear-gradient(transparent ${edge}%, rgb(0 0 0 / ${start}))`);
  }
}

export function paintSvgTextEffects(glyphs: SVGElement, defs: SVGDefsElement, style: Fields) {
  const inner = records(style.textEffects).find(effect=>effect.type==='innerShdw');
  if (inner) glyphs.style.filter=drawingInnerShadow(defs,inner);
  const effects = records(style.textEffects).filter(effect => effect.type === 'outerShdw' || effect.type === 'glow');
  if (!effects.length) return;
  const id = 'slide-glyph-filter-' + crypto.randomUUID();
  const filter = vector('filter', { id, x: '-75%', y: '-150%', width: '250%', height: '500%', 'color-interpolation-filters': 'sRGB' });
  for (const effect of effects) {
    const sample = shadow(effect);
    filter.append(vector('feDropShadow', { dx: sample.x, dy: sample.y, stdDeviation: sample.radius * .5,
      'flood-color': sample.color, 'flood-opacity': sample.opacity }));
  }
  defs.append(filter);
  if (inner) glyphs.style.filter += ' url(#'+id+')';
  else glyphs.setAttribute('filter', 'url(#' + id + ')');
}

function depthPlane(front: HTMLElement | SVGSVGElement, ink: string, id: string) {
  if (front instanceof SVGSVGElement) {
    const copy = vector('svg', { viewBox: front.getAttribute('viewBox') ?? '', preserveAspectRatio: 'none' });
    const defs = vector('defs', {});
    const colorId = id + '-depth-' + crypto.randomUUID();
    const filter = vector('filter', { id: colorId, 'color-interpolation-filters': 'sRGB' });
    filter.append(vector('feFlood', { 'flood-color': ink }), vector('feComposite', { in2: 'SourceAlpha', operator: 'in' }));
    defs.append(filter);
    copy.append(defs, vector('use', { href: '#' + id, filter: 'url(#' + colorId + ')' }));
    return copy;
  }
  const copy = front.ownerDocument.importNode(front, true);
  for (const element of [copy, ...copy.querySelectorAll<HTMLElement>('span, a')]) {
    element.style.color = ink;
    element.style.background = 'none';
    element.style.removeProperty('filter');
    element.style.removeProperty('-webkit-text-stroke');
    element.style.removeProperty('-webkit-box-reflect');
    element.removeAttribute('data-slide-text-offset');
  }
  return copy;
}

export function mountSlideTextScene(holder: HTMLElement, front: HTMLElement | SVGSVGElement, layout: Fields,
  height: number, points: (value: number) => string) {
  const material = object(layout.textFormat3d), rotation = object(layout.textRotation3d);
  if (!layout.textFormat3d && !layout.textRotation3d) return;
  const frame = document.createElement('div');
  const scene = document.createElement('div');
  frame.dataset.slideTextScene = '';
  scene.dataset.slideTextRotation = [numeric(rotation.x), numeric(rotation.y), numeric(rotation.z)].join(',');
  scene.dataset.slideTextDepth = String(numeric(material.depth));
  Object.assign(frame.style, { position: 'absolute', inset: '0', pointerEvents: 'none' });
  Object.assign(scene.style, { position: 'absolute', inset: '0', transformStyle: 'preserve-3d' });
  scene.style.transform = `rotateZ(${numeric(rotation.z)}deg) rotateY(${-numeric(rotation.y)}deg) rotateX(${-numeric(rotation.x)}deg)`;
  if (String(rotation.camera).startsWith('perspective')) {
    const fov = Math.max(1, Math.min(150, numeric(rotation.fieldOfView) || 45)) * Math.PI / 180;
    frame.style.perspective = points(height / (2 * Math.tan(fov / 2)));
  }
  const svgGroup = front instanceof SVGSVGElement ? front.querySelector('g') : undefined;
  const id = 'slide-text-3d-' + crypto.randomUUID();
  if (svgGroup) svgGroup.id = id;
  const ink = solidColor(material.extrusionColor) || '#575258';
  const depth = numeric(material.depth);
  const layers = depth > 0 ? Math.min(48, Math.ceil(depth * 2)) : 0;
  const bevel = object(material.topBevel);
  const backBevel = object(material.bottomBevel);
  const bevelHeight = numeric(bevel.height), backHeight = numeric(backBevel.height);
  const bevelWidth = numeric(bevel.width), backWidth = numeric(backBevel.width);
  for (let layer = layers; layer >= 1; layer--) {
    const step = depth * layer / layers;
    const plane = depthPlane(front, ink, id);
    const softness = material.material === 'metal' ? 22 : material.material === 'plastic' ? 15 : 7;
    const bright = 100 + (1 - layer / layers) * softness;
    const taper = Math.max(0, ...[bevelHeight ? (1 - step / bevelHeight) * bevelWidth : 0,
      backHeight ? (1 - (depth - step) / backHeight) * backWidth : 0]);
    Object.assign(plane.style, { position: 'absolute', inset: '0', width: '100%', height: '100%', pointerEvents: 'none',
      transform: `translateZ(${points(-step)})`, filter: `brightness(${bright}%)` });
    if (taper && plane instanceof HTMLElement) plane.style.setProperty('-webkit-text-stroke', points(taper) + ' ' + ink);
    plane.setAttribute('aria-hidden', 'true');
    plane.dataset.slideExtrusionLayer = '';
    scene.append(plane);
  }
  const contour = numeric(material.contour), contourColor = solidColor(material.contourColor);
  if (contour > 0 && contourColor) {
    front.style.setProperty('-webkit-text-stroke', points(contour) + ' ' + contourColor);
    front.style.setProperty('stroke', contourColor);
    front.style.setProperty('stroke-width', points(contour));
    front.style.setProperty('paint-order', 'stroke fill');
  }
  scene.append(front);
  frame.append(scene);
  holder.append(frame);
}
